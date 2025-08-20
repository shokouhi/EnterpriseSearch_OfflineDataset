"""
Script to generate search queries and extract surrounding text around a URL
reference using a large language model (LLM).

This utility is designed to process a tab‑separated values (TSV) file where
each line describes a pair of resources: a Wikipedia article (``url1``) and
another document (``url2``). The TSV format is expected to be::

    <id> <title1> <url1> <url2>

For each row the script looks up the corresponding local copies of the two
documents inside ``wiki_urls`` and ``doc_urls`` directories. Files in
these directories are named with the row ``id`` as a prefix (for example
``29658716_Thames_Materials.txt``). If both local copies are found the
script reads their contents and, when possible, extracts metadata from the
second document (e.g. author or modification date).

The core of the script is a call to an Azure OpenAI chat model. The prompt
passed to the model clearly delineates the article and document contents,
asks for two tasks (extracting snippets of text surrounding any mention of
``url2`` in the article and drafting search queries a user might issue to
discover ``url2``), and specifies the expected JSON output format. Clear
syntax and explicit instructions help the model produce structured
responses. The prompt breaks the problem into
two steps because research shows that LLMs perform better when
instructions are broken down. Finally the
prompt primes the model to output JSON only, which simplifies parsing.

Two output TSV files are produced:

* ``SuggestedQueries.tsv`` – columns: ``id``, ``title1``, ``url1``, ``url2``
  followed by each search query in its own tab‑separated field.
* ``SurroundingText.tsv`` – columns: ``id``, ``title1``, ``url1``, ``url2``
  followed by each snippet of surrounding text (one field per snippet).

This script requires access to an Azure OpenAI deployment. The following
environment variables must be set:

``AZURE_OPENAI_ENDPOINT``
    The endpoint of your Azure OpenAI resource, e.g. ``https://myresource.openai.azure.com``.

``AZURE_OPENAI_KEY``
    The API key associated with your Azure OpenAI resource.

``AZURE_OPENAI_DEPLOYMENT``
    The name of the specific model deployment to use (for example
    ``gpt-4o``). This deployment must support the chat/completions
    endpoint.

Optional environment variables allow you to configure input and output
locations:

``INPUT_TSV`` (default: ``subsampled_docs_with_title.tsv``)
    Path to the TSV file containing ``id``, ``title1``, ``url1``, ``url2``.

``WIKI_DIR`` (default: ``wiki_urls``)
    Directory containing the local dumps of the Wikipedia articles.

``DOC_DIR`` (default: ``doc_urls``)
    Directory containing the local dumps of the external documents.

``OUTPUT_QUERIES`` (default: ``SuggestedQueries.tsv``)
    Path for the generated search queries TSV.

``OUTPUT_SURROUNDINGS`` (default: ``SurroundingText.tsv``)
    Path for the generated surrounding text TSV.

``LLM_MAX_TOKENS`` (default: ``1024``)
    Maximum number of tokens to generate in the LLM response. Increase this
    to avoid "max_tokens reached" errors.

``CONCURRENCY`` (default: ``3``)
    Number of concurrent LLM calls to make. Increase this to process faster,
    but be mindful of API rate limits.

``BATCH_SIZE`` (default: ``200``)
    Number of tasks to submit in a single asyncio.gather() call. Adjust
    for memory usage or to tune throughput.

Example usage::

    # Example for PowerShell
    $env:AZURE_OPENAI_ENDPOINT='https://myresource.openai.azure.com'
    $env:AZURE_OPENAI_KEY='<secret>'
    $env:AZURE_OPENAI_DEPLOYMENT='gpt-4o'
    $env:LLM_MAX_TOKENS='4096'
    python generate_surrounding_and_queries.py

    # Example for Linux/macOS
    AZURE_OPENAI_ENDPOINT=https://myresource.openai.azure.com \
    AZURE_OPENAI_KEY=<secret> \
    AZURE_OPENAI_DEPLOYMENT=gpt-4o \
    LLM_MAX_TOKENS=4096 \
    python generate_surrounding_and_queries.py

"""
import csv
import io
import json
import os
import re
import sys
import tempfile
import time
from typing import Dict, List, Optional, Tuple
from urllib.parse import urlparse
import requests
from azure.storage.blob import BlobClient  # pip install azure-storage-blob
import asyncio
import random
from typing import Dict, List, Optional


def read_tsv(path_or_url: str) -> str:
    """Read content from a local file or a URL."""
    if path_or_url.startswith("http"):
        print(f"DEBUG: Reading TSV from URL: {path_or_url}", file=sys.stderr)
        resp = requests.get(path_or_url, timeout=60)
        resp.raise_for_status()
        return resp.text
    else:
        print(f"DEBUG: Reading TSV from local path: {path_or_url}", file=sys.stderr)
        with open(path_or_url, "r", encoding="utf-8", errors="ignore") as f:
            return f.read()


def _ensure_parent_dir(local_path: str):
    """Ensure the parent directory of a local path exists."""
    d = os.path.dirname(local_path)
    if d:
        os.makedirs(d, exist_ok=True)

def _local_target_for(url_or_path: str, default_name: str):
    """Return local path to write to. If dest is URL, use temp dir."""
    if url_or_path.startswith("http"):
        return os.path.join(tempfile.gettempdir(), default_name)
    return url_or_path

def _upload_if_url(dest: str, local_path: str):
    """If dest is a SAS URL, upload the local file to it."""
    if dest.startswith("http"):
        print(f"DEBUG: Uploading {local_path} to URL: {dest}", file=sys.stderr)
        bc = BlobClient.from_blob_url(dest)
        with open(local_path, "rb") as f:
            bc.upload_blob(f, overwrite=True)
        print("DEBUG: Upload complete.", file=sys.stderr)


def extract_docx_text_and_metadata(path: str) -> Tuple[str, Dict[str, str]]:
    """Extract text and core metadata from a .docx file."""
    text: str = ""
    metadata: Dict[str, str] = {}
    try:
        import docx  # type: ignore
        doc = docx.Document(path)
        text = "\n".join(p.text for p in doc.paragraphs if p.text)
        core = doc.core_properties
        metadata = {
            "author": core.author or "",
            "title": core.title or "",
            "subject": core.subject or "",
            "keywords": core.keywords or "",
            "created": core.created.isoformat() if getattr(core, "created", None) else "",
            "modified": core.modified.isoformat() if getattr(core, "modified", None) else "",
            "last_modified_by": core.last_modified_by or "",
        }
        return text, metadata
    except ImportError:
        print("WARNING: python-docx not installed. Docx parsing will be minimal.", file=sys.stderr)
    except Exception as e:
        print(f"WARNING: python-docx failed to parse {path}: {e}", file=sys.stderr)
    
    try:
        import zipfile
        from xml.etree import ElementTree as ET
        with zipfile.ZipFile(path) as zf:
            try:
                xml_bytes = zf.read("word/document.xml")
                xml_str = xml_bytes.decode("utf-8", errors="ignore")
                text = re.sub(r"<[^>]+>", " ", xml_str)
                text = re.sub(r"\s+", " ", text).strip()
            except KeyError:
                text = ""
            metadata = {}
            try:
                core_xml = zf.read("docProps/core.xml").decode("utf-8", errors="ignore")
                namespaces = {
                    "cp": "http://schemas.openxmlformats.org/package/2006/metadata/core-properties",
                    "dc": "http://purl.org/dc/elements/1.1/",
                    "dcterms": "http://purl.org/dc/terms/",
                }
                root = ET.fromstring(core_xml)
                author = root.find("dc:creator", namespaces)
                title = root.find("dc:title", namespaces)
                created = root.find("dcterms:created", namespaces)
                modified = root.find("dcterms:modified", namespaces)
                metadata = {
                    "author": author.text if author is not None else "",
                    "title": title.text if title is not None else "",
                    "created": created.text if created is not None else "",
                    "modified": modified.text if modified is not None else "",
                }
            except Exception:
                pass
        return text, metadata
    except Exception as e:
        print(f"WARNING: Fallback DOCX parser failed for {path}: {e}", file=sys.stderr)
        return "", {}


def extract_pdf_text_and_metadata(path: str) -> Tuple[str, Dict[str, str]]:
    """Extract text and metadata from a PDF file using PyPDF2 if available."""
    try:
        from PyPDF2 import PdfReader  # type: ignore
        print(f"DEBUG: Parsing PDF with PyPDF2: {path}", file=sys.stderr)
        reader = PdfReader(path)
        text_parts: List[str] = []
        for page in reader.pages:
            try:
                page_text = page.extract_text() or ""
                text_parts.append(page_text)
            except Exception:
                continue
        text = "\n".join(text_parts)
        raw_meta = reader.metadata or {}
        metadata = {}
        for k, v in raw_meta.items():
            key = k.strip('/').lower()
            if isinstance(v, str):
                metadata[key] = v
        return text, metadata
    except ImportError:
        print("WARNING: PyPDF2 not installed. PDF parsing will be skipped.", file=sys.stderr)
        return "", {}
    except Exception as e:
        print(f"WARNING: PyPDF2 failed to parse {path}: {e}", file=sys.stderr)
        return "", {}


def load_file_content(path: str) -> Tuple[str, Dict[str, str]]:
    """Read a file and, if possible, extract text and metadata."""
    print(f"DEBUG: Loading file content from {path}", file=sys.stderr)
    ext = os.path.splitext(path)[1].lower()
    if ext == ".docx":
        return extract_docx_text_and_metadata(path)
    if ext == ".pdf":
        return extract_pdf_text_and_metadata(path)
    try:
        with open(path, "r", encoding="utf-8", errors="ignore") as f:
            return f.read(), {}
    except Exception:
        print(f"WARNING: Failed to read file {path} as text. Skipping.", file=sys.stderr)
        return "", {}


def build_prompt(title1: str, url1: str, content1: str, url2: str,
                 content2: str, metadata2: Dict[str, str],
                 max_snippets: int = 5, max_queries: int = 5) -> str:
    """Create a structured prompt for the LLM."""
    print("DEBUG: Building LLM prompt...", file=sys.stderr)
    max_chars = int(os.environ.get("MAX_INPUT_CHARS", "15000"))
    content1 = content1[:max_chars]
    content2 = content2[:max_chars]
    
    if len(content1) == max_chars:
        print(f"WARNING: Article content truncated to {max_chars} chars.", file=sys.stderr)
    if len(content2) == max_chars:
        print(f"WARNING: Document content truncated to {max_chars} chars.", file=sys.stderr)

    meta_lines: List[str] = []
    for k, v in metadata2.items():
        if v:
            meta_lines.append(f"{k}: {v}")
    meta_block = ""
    if meta_lines:
        meta_block = "---\nDOCUMENT_METADATA:\n" + "\n".join(meta_lines) + "\n"

    prompt = (
        f"You are an AI assistant that analyses document pairs.\n"
        f"ARTICLE_TITLE: {title1}\n"
        f"URL1: {url1}\n"
        f"URL2: {url2}\n"
        f"---\nWIKIPEDIA_ARTICLE:\n{content1}\n"
        f"---\nEXTERNAL_DOCUMENT:\n{content2}\n"
        f"{meta_block}"
        "Follow your chain of thought to complete these tasks.\n"
        "Task 1: In the WIKIPEDIA_ARTICLE, find every occurrence where URL2 "
        "or its corresponding hyperlink is mentioned. For each occurrence, "
        "extract up to 100 characters immediately before and after the link. "
        "Return these pieces of surrounding text as a list of strings.\n"
        "Task 2: Using the content and any available metadata of the EXTERNAL_DOCUMENT, "
        "and considering how it is referenced in the article, generate up to "
        f"{max_queries} natural language search queries a typical user might use "
        "to find URL2 or its file using a web or enterprise search engine. "
        "Queries should be concise, realistic, and not duplicates\n."
        "Your queries should be inspired by the content of URL2 including its body, title and if available the metadata associated with the file (e.g. author and timestamp)"
        "User the metadata of Office files when they are available to generate queries that are more likely to be used by a user trying to find the file."
        "Note that the user we are trying to emulate is an enterprise user, so web actions such as downloadin the file are not relevant.\n"
        "You MAY include site: and filetype: operators.\n"
        "IMPORTANT: Include **at least one very short query** (2–3 words, no punctuation), e.g."
        "\"kmdf architecture\", \"nottingham declaration\", \"derrida glas\".\n"
        "Generate 5 queries per call\n"
        "Respond ONLY with a JSON object with EXACTLY two keys:\n"
        "  \"surrounding_texts\": an array of strings\n"
        "  \"suggested_queries\": an array of strings\n"
        "Do not include any prose, explanations, or extra keys\n"        
    )
    return prompt


def _parse_json_robust(raw: str) -> Dict[str, List[str]]:
    """Robustly parse model output into the required dict."""
    def _empty():
        return {"surrounding_texts": [], "suggested_queries": []}
    if not raw:
        return _empty()
    s = raw.strip()
    if s.startswith("```"):
        s = s.strip("`")
        if s[:4].lower() == "json":
            s = s[4:]
        s = s.strip()
    try:
        obj = json.loads(s)
    except Exception:
        start = s.find("{")
        end   = s.rfind("}")
        if start == -1 or end == -1 or end <= start:
            print("LLM JSON parse failed: no brace block", file=sys.stderr)
            return _empty()
        candidate = s[start:end+1]
        candidate = candidate.replace("“", '"').replace("”", '"').replace("’", "'")
        candidate = re.sub(r",\s*([}\]])", r"\1", candidate)
        try:
            obj = json.loads(candidate)
        except Exception as e:
            print(f"LLM JSON parse failed after repair: {e}", file=sys.stderr)
            return _empty()
    st = obj.get("surrounding_texts", []) or []
    sq = obj.get("suggested_queries", []) or []
    if not isinstance(st, list): 
        st = []
    if not isinstance(sq, list): 
        sq = []
    return {"surrounding_texts": st, "suggested_queries": sq}


async def async_call_llm(prompt: str, deployment: str, endpoint: str, key: str,
                         temperature: Optional[float] = None, max_tokens: int = 1024) -> Dict[str, List[str]]:
    """Azure OpenAI async call using openai>=1.x (AsyncAzureOpenAI)."""
    try:
        from openai import AsyncAzureOpenAI, APIStatusError
    except ImportError:
        print("ERROR: openai package not installed. Cannot call LLM.", file=sys.stderr)
        return {"surrounding_texts": [], "suggested_queries": []}

    api_version = os.environ.get("AZURE_OPENAI_API_VERSION", "2024-08-01-preview")
    client = AsyncAzureOpenAI(api_key=key, api_version=api_version, azure_endpoint=endpoint)
    messages = [{"role": "user", "content": prompt}]
    max_attempts = int(os.environ.get("LLM_MAX_ATTEMPTS", "5"))
    base_sleep   = float(os.environ.get("LLM_BASE_SLEEP", "0.6"))
    use_max_completion = True
    with_temperature   = temperature is not None
    try_schema  = True
    try_object  = True
    json_schema = {
        "type": "json_schema",
        "json_schema": {
            "name": "pair_analysis",
            "schema": {
                "type": "object",
                "properties": {
                    "surrounding_texts": {"type": "array", "items": {"type": "string"}},
                    "suggested_queries": {"type": "array", "items": {"type": "string"}}
                },
                "required": ["surrounding_texts", "suggested_queries"],
                "additionalProperties": False
            }
        }
    }

    for attempt in range(1, max_attempts + 1):
        try:
            kwargs = dict(model=deployment, messages=messages, n=1)
            if with_temperature:
                kwargs["temperature"] = float(temperature)
            if use_max_completion:
                kwargs["max_completion_tokens"] = max_tokens
            else:
                kwargs["max_tokens"] = max_tokens
            if try_schema:
                kwargs["response_format"] = json_schema
            elif try_object:
                kwargs["response_format"] = {"type": "json_object"}
            
            print(f"DEBUG: Attempt {attempt} of {max_attempts} to call LLM...", file=sys.stderr)
            resp = await client.chat.completions.create(**kwargs)
            content = (resp.choices[0].message.content or "").strip()
            print(f"DEBUG: LLM call succeeded on attempt {attempt}.", file=sys.stderr)
            return _parse_json_robust(content)

        except APIStatusError as e:
            if e.status_code == 400:
                emsg = (getattr(e, "response", None).text if getattr(e, "response", None) else str(e))
                print(f"WARNING: LLM call failed with 400. Attempting to adjust parameters. Message: {emsg}", file=sys.stderr)
                if ("response_format" in emsg and "json_schema" in emsg) and try_schema:
                    try_schema = False
                    continue
                if ("response_format" in emsg and "json_object" in emsg) and try_object:
                    try_object = False
                    continue
                if ("Unsupported parameter: 'max_completion_tokens'" in emsg) and use_max_completion:
                    use_max_completion = False
                    continue
                if ("Unsupported parameter: 'max_tokens'" in emsg) and (not use_max_completion):
                    use_max_completion = True
                    continue
                if ("Unsupported value: 'temperature'" in emsg) and with_temperature:
                    with_temperature = False
                    continue
                print(f"ERROR: LLM call failed after parameter adjustments: {e}", file=sys.stderr)
                return {"surrounding_texts": [], "suggested_queries": []}
            if e.status_code in (429, 500, 502, 503, 504):
                retry_after = 0.0
                try:
                    if e.response is not None:
                        ra = e.response.headers.get("retry-after")
                        if ra: retry_after = float(ra)
                except Exception:
                    retry_after = 0.0
                backoff = min(base_sleep * (2 ** (attempt - 1)), 6.0)
                sleep_s = max(retry_after, backoff) * (0.85 + 0.3 * random.random())
                print(f"WARNING: LLM call failed with {e.status_code}. Retrying in {sleep_s:.2f}s...", file=sys.stderr)
                if attempt == max_attempts:
                    print(f"ERROR: LLM call failed after max retries: {e}", file=sys.stderr)
                    return {"surrounding_texts": [], "suggested_queries": []}
                await asyncio.sleep(sleep_s)
                continue
            print(f"ERROR: LLM call failed with unhandled error: {e}", file=sys.stderr)
            return {"surrounding_texts": [], "suggested_queries": []}
        except Exception as e:
            print(f"ERROR: LLM call failed with unexpected exception: {e}", file=sys.stderr)
            return {"surrounding_texts": [], "suggested_queries": []}


async def run_pipeline_async(rows: List[List[str]],
                             wiki_index: Dict[str, str],
                             doc_index: Dict[str, str],
                             endpoint: str, key: str, deployment: str,
                             queries_local: str, surround_local: str) -> None:
    """Fan out LLM calls with bounded concurrency and streaming writes."""
    concurrency   = int(os.environ.get("CONCURRENCY", "3"))
    max_tokens    = int(os.environ.get("LLM_MAX_TOKENS", "1024"))
    fsync_every_n = int(os.environ.get("FSYNC_EVERY", "5"))
    write_header  = os.environ.get("WRITE_HEADER", "0") == "1"

    # CRITICAL FIX: The semaphore must be defined here, outside the process_row function.
    sem = asyncio.Semaphore(concurrency)

    qf = open(queries_local, "a", encoding="utf-8", newline="", buffering=1)
    sf = open(surround_local, "a", encoding="utf-8", newline="", buffering=1)
    qw = csv.writer(qf, delimiter="\t")
    sw = csv.writer(sf, delimiter="\t")

    if write_header and os.path.getsize(queries_local) == 0:
        qw.writerow(["id", "title1", "url1", "url2", "queries..."])
    if write_header and os.path.getsize(surround_local) == 0:
        sw.writerow(["id", "title1", "url1", "url2", "surrounding_texts..."])
    qf.flush(); sf.flush()

    lock = asyncio.Lock()
    write_count = 0
    total_processed = 0

    async def process_row(rec_id: str, title1: str, url1: str, url2: str):
        nonlocal write_count, total_processed

        wiki_path = wiki_index.get(rec_id)
        doc_path  = doc_index.get(rec_id)
        if not (wiki_path and doc_path):
            print(f"INFO: Skipping row {rec_id} due to missing files.", file=sys.stderr)
            return

        wiki_content, _      = load_file_content(wiki_path)
        doc_content, docmeta = load_file_content(doc_path)
        if not (wiki_content.strip() or doc_content.strip()):
            print(f"INFO: Skipping row {rec_id} due to empty content.", file=sys.stderr)
            return
        
        prompt = build_prompt(title1, url1, wiki_content, url2, doc_content, docmeta)

        async with sem:
            res = await async_call_llm(
                prompt, deployment, endpoint, key,
                temperature=None,
                max_tokens=max_tokens
            )

        sq = res.get("suggested_queries", []) or []
        st = res.get("surrounding_texts", []) or []

        async with lock:
            if sq:
                qw.writerow([rec_id, title1, url1, url2] + sq)
                qf.flush()
                write_count += 1
            if st:
                sw.writerow([rec_id, title1, url1, url2] + st)
                sf.flush()
                write_count += 1
            total_processed += 1
            if total_processed % 10 == 0:
                print(f"INFO: Processed {total_processed} items. Last processed: {rec_id}", file=sys.stderr)
            if fsync_every_n > 0 and (write_count % fsync_every_n == 0):
                try:
                    os.fsync(qf.fileno())
                    os.fsync(sf.fileno())
                    print(f"DEBUG: fsync'd files after {write_count} writes.", file=sys.stderr)
                except Exception:
                    pass

    try:
        tasks = [process_row(r[0], r[1], r[2], r[3]) for r in rows if len(r) >= 4]
        batch_size = int(os.environ.get("BATCH_SIZE", "200"))
        print(f"INFO: Starting async processing with concurrency={concurrency} and batch_size={batch_size}", file=sys.stderr)
        for i in range(0, len(tasks), batch_size):
            await asyncio.gather(*tasks[i:i+batch_size])
    finally:
        try:
            qf.flush(); sf.flush()
            try:
                os.fsync(qf.fileno()); os.fsync(sf.fileno())
                print("DEBUG: Final fsync on close.", file=sys.stderr)
            except Exception:
                pass
        finally:
            qf.close()
            sf.close()


def main() -> None:
    print("INFO: Starting script...", file=sys.stderr)
    # -------- env / paths --------
    input_tsv = os.environ.get("INPUT_TSV", "subsampled_docs_with_title.tsv")
    wiki_dir  = os.environ.get("WIKI_DIR", "wiki_urls")
    doc_dir   = os.environ.get("DOC_DIR", "doc_urls")
    output_queries  = os.environ.get("OUTPUT_QUERIES", "SuggestedQueries.tsv")
    output_surround = os.environ.get("OUTPUT_SURROUNDINGS", "SurroundingText.tsv")
    queries_local  = _local_target_for(output_queries,  "SuggestedQueries.tsv")
    surround_local = _local_target_for(output_surround, "SurroundingText.tsv")
    _ensure_parent_dir(queries_local)
    _ensure_parent_dir(surround_local)
    print(f"INFO: Output files will be written to {queries_local} and {surround_local}", file=sys.stderr)

    # -------- Azure OpenAI config --------
    endpoint   = os.environ.get("AZURE_OPENAI_ENDPOINT")
    key        = os.environ.get("AZURE_OPENAI_KEY")
    deployment = os.environ.get("AZURE_OPENAI_DEPLOYMENT")
    if not all([endpoint, key, deployment]):
        print("ERROR: Missing Azure OpenAI configuration. Set AZURE_OPENAI_ENDPOINT, "
              "AZURE_OPENAI_KEY, and AZURE_OPENAI_DEPLOYMENT.", file=sys.stderr)
        sys.exit(1)

    # -------- load TSV (local path OR SAS URL) --------
    try:
        tsv_text = read_tsv(input_tsv)
    except Exception as e:
        print(f"ERROR: Failed to load INPUT_TSV: {e}", file=sys.stderr)
        sys.exit(1)

    rows: List[List[str]] = []
    ids_needed: set = set()
    for line in tsv_text.splitlines():
        if not line.strip():
            continue
        r = line.split("\t")
        if len(r) < 4:
            continue
        rows.append(r)
        ids_needed.add(r[0])
    print(f"INFO: Found {len(rows)} potential rows in the input TSV.", file=sys.stderr)

    # -------- build fast prefix indexes --------
    def build_prefix_index(dir_path: str, target_ids: set) -> Dict[str, str]:
        mapping: Dict[str, str] = {}
        if not os.path.isdir(dir_path) or not target_ids:
            return mapping
        remaining = set(target_ids)
        try:
            with os.scandir(dir_path) as it:
                for entry in it:
                    if not entry.is_file():
                        continue
                    name = entry.name
                    pos = name.find("_")
                    if pos <= 0:
                        continue
                    id_prefix = name[:pos]
                    if id_prefix in remaining:
                        mapping[id_prefix] = os.path.join(dir_path, name)
                        remaining.remove(id_prefix)
                        if not remaining:
                            break
        except Exception as e:
            print(f"WARNING: Index build failed for {dir_path}: {e}", file=sys.stderr)
        return mapping

    wiki_index = build_prefix_index(wiki_dir, ids_needed)
    doc_index  = build_prefix_index(doc_dir,  ids_needed)
    print(f"INFO: Found {len(wiki_index)} wiki files and {len(doc_index)} doc files.", file=sys.stderr)

    # -------- kick off async pipeline --------
    print("INFO: Launching asynchronous LLM pipeline...", file=sys.stderr)
    asyncio.run(
        run_pipeline_async(
            rows, wiki_index, doc_index,
            endpoint, key, deployment,
            queries_local, surround_local
        )
    )

    # -------- upload outputs if env points to SAS URLs --------
    _upload_if_url(output_queries,  queries_local)
    _upload_if_url(output_surround, surround_local)

    print(f"INFO: Script finished. Outputs are in {queries_local} and {surround_local}", file=sys.stderr)


if __name__ == "__main__":
    main()