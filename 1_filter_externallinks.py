# filter_externallinks.py
import io, gzip, re, argparse
from typing import Iterator
from urllib.parse import urlsplit, urlunsplit
from azure.storage.blob import BlobClient

DOC_EXT = re.compile(r'\.(pdf|doc|docx|xls|xlsx|ppt|pptx|odt|ods|odp|rtf)(?:[#?].*)?$', re.I)
print(f"Document extensions pattern: {DOC_EXT.pattern}", flush=True)

# Global counter for debugging
total_stmts = 0

def chunk_reader(it: Iterator[bytes]) -> io.RawIOBase:
    class _R(io.RawIOBase):
        def __init__(self): self._it, self._buf, self._eof = iter(it), bytearray(), False
        def readable(self): return True
        def read(self, n: int=-1) -> bytes:
            if self._eof and not self._buf: return b""
            def fill(m):
                while len(self._buf)<m and not self._eof:
                    try: self._buf.extend(next(self._it))
                    except StopIteration: self._eof=True; break
            if n<0: fill(1<<60); out=bytes(self._buf); self._buf.clear(); return out
            fill(n); out=bytes(self._buf[:n]); del self._buf[:n]; return out
    return _R()

def iter_insert_rows_externallinks(text_stream: io.TextIOBase):
    # Expects INSERT statements like: INSERT INTO `externallinks` VALUES (...),(...);
    ins = False; buf=[]
    for line in text_stream:
        if not ins and line.lstrip().upper().startswith("INSERT INTO"):
            ins=True; buf=[line]
            if ";" in line:
                yield "".join(buf); buf=[]; ins=False
        elif ins:
            buf.append(line)
            if ";" in line:
                yield "".join(buf); buf=[]; ins=False

# NEW: tiny helpers for URL cleanup
def _strip_trailing_www_artifact(url: str) -> str:
    """
    MediaWiki externallinks dumps sometimes yield URLs that look like 'http://example.com/www'
    where the final '/www' is an artifact/terminator. If the path is exactly '/www' (optionally with a trailing slash)
    and there's no query/fragment, collapse it to '/'. Otherwise leave as-is.
    """
    try:
        s = urlsplit(url)
        if s.query or s.fragment:
            return url
        if s.path in ("/www", "/www/"):
            s = s._replace(path="/")
            return urlunsplit(s)
        return url
    except Exception:
        return url

def _normalize_slashes(url: str) -> str:
    """Collapse double slashes in path (but not the scheme //) and ensure path starts with '/'."""
    try:
        s = urlsplit(url)
        p = s.path or "/"
        # collapse multiple slashes
        while '//' in p:
            p = p.replace('//', '/')
        if not p.startswith('/'):
            p = '/' + p
        s = s._replace(path=p)
        return urlunsplit(s)
    except Exception:
        return url

def clean_wiki_url(url: str) -> str:
    """Full normalization pipeline for constructed URLs."""
    url = _strip_trailing_www_artifact(url)
    url = _normalize_slashes(url)
    return url

def parse_values(stmt: str):
    """Parse INSERT VALUES statements from SQL dump.
    Expected format: INSERT INTO externallinks VALUES (id,from_id,'domain','path'),(...)

    We reconstruct URL as:
      scheme://reversed_domain_parts + normalized_path

    NOTE: We keep 'http' as default scheme (dumps don't reliably preserve https),
    but you can post-process to upgrade to https if you wish.
    """
    global total_stmts
    total_stmts += 1

    m = stmt.find("VALUES")
    if m < 0:
        return
    s = stmt[m+6:].strip()
    if s.endswith(";"): s = s[:-1]
    if s.startswith("("): s = s[1:]
    if s.endswith(")"): s = s[:-1]
    parts = s.split("),(")

    # Precompiled pattern: either a quoted string (with escaped quotes) or a number
    token_pat = re.compile(r"'((?:\\'|[^'])*)'|(\d+)")

    for p in parts:
        try:
            fields = token_pat.findall(p)
            # fields is a list of tuples: (string_match, number_match)
            # We expect at least: id (num), from_id (num), domain (str), path (str)
            if not fields or len(fields) < 4:
                continue

            # Safely extract by type rather than position assumptions where possible
            # Here we still rely on the known order: num, num, str, str
            # (If your dump differs, adjust indices or add heuristics.)
            # el_from: second numeric field
            # fields[x][1] is number group; fields[x][0] is string group
            nums = [int(n) for (sval, n) in fields if n]
            strs = [sval.replace("\\'", "'") for (sval, n) in fields if sval != ""]

            if len(nums) < 2 or len(strs) < 2:
                continue

            el_from = nums[1]  # second numeric is page id this link comes from
            domain = strs[0]
            path = strs[1]

            # Clean domain/path of accidental scheme prefixes stored in either part
            for proto in ("http://", "https://"):
                domain = domain.replace(proto, "")
                path = path.replace(proto, "")

            # Reverse dotted domain parts like 'com.example.www' -> 'www.example.com'
            domain_parts = [part for part in domain.split('.') if part]
            domain_parts.reverse()
            fixed_domain = '.'.join(domain_parts).strip('.').strip()

            # Strip leading/trailing dots from path and whitespace
            path = path.strip().lstrip('.').strip()

            # If path seems to erroneously start with another hostname (artifact),
            # keep only the path portion after the first slash
            if '/' in path:
                first, rest = path.split('/', 1)
                if '.' in first and len(rest) >= 0:
                    path = '/' + rest
            # Ensure path starts with '/'
            if not path.startswith('/'):
                path = '/' + path if path else '/'

            # Construct URL (defaulting to http)
            url = 'http://' + fixed_domain + path

            # UPDATED: fix trailing '/www' artifact and normalize slashes
            url = clean_wiki_url(url)

            yield el_from, url

        except Exception as e:
            if total_stmts < 5:  # Only show first few errors
                print(f"Warning: Failed to parse value: {e}\nValue: {p[:100]}...", flush=True)
            continue

def main():
    ap = argparse.ArgumentParser("Filter externallinks for document URLs; write TSV: page_id\turl")
    ap.add_argument("--src-sas-url", required=False, help="Source blob SAS URL")
    ap.add_argument("--dst-sas-url", required=False, help="Destination blob SAS URL")
    ap.add_argument("--local-input", required=False, help="Local input file path")
    ap.add_argument("--local-output", default="doc_urls.tsv", help="Local output file path")
    args = ap.parse_args()

    # Create a streaming buffer for output
    out = io.BytesIO()

    is_azure = False  # NEW: initialize to avoid UnboundLocal
    if args.src_sas_url and args.dst_sas_url:
        # Azure blob mode
        src = BlobClient.from_blob_url(args.src_sas_url)
        dst = BlobClient.from_blob_url(args.dst_sas_url)
        print("Starting streaming from Azure blob...", flush=True)
        dl = src.download_blob(max_concurrency=4)
        raw = chunk_reader(dl.chunks())
        is_azure = True
    else:
        # Local file mode
        input_file = args.local_input if args.local_input else "externallinks.sql"
        print(f"Reading from local file: {input_file}", flush=True)
        try:
            raw = open(input_file, "rb")
        except FileNotFoundError:
            print(f"Error: Local input file '{input_file}' not found.")
            print("Please either:")
            print("1. Provide --src-sas-url and --dst-sas-url for Azure blob storage")
            print("2. Create a local file named 'externallinks.sql'")
            print("3. Specify a local input file with --local-input")
            return

    kept = 0
    total_stmts_local = 0
    total_urls = 0
    print("Processing SQL file...", flush=True)

    # Handle both gzipped and non-gzipped files
    try:
        file_obj = gzip.GzipFile(fileobj=raw, mode="rb")
        file_obj.read(1)
        file_obj.seek(0)
        print("Processing gzipped SQL file...", flush=True)
    except (OSError, IOError):
        try:
            raw.seek(0)
        except Exception:
            pass
        file_obj = raw
        print("Processing uncompressed SQL file...", flush=True)

    # Process the file
    with io.TextIOWrapper(file_obj, encoding="utf-8", errors="ignore", newline="") as text:
        for stmt in iter_insert_rows_externallinks(text):
            total_stmts_local += 1
            if total_stmts_local % 100 == 0:
                print(f"Processed {total_stmts_local} INSERT statements, found {kept} document URLs...", flush=True)

            for page_id, url in parse_values(stmt):
                total_urls += 1
                if total_urls % 100000 == 0:
                    print(f"Sample URL being processed: {url[:100]}{'...' if len(url) > 100 else ''}", flush=True)

                # Check URL extension
                if DOC_EXT.search(url):
                    out.write(f"{page_id}\t{url}\n".encode("utf-8"))
                    kept += 1
                    if kept % 10000 == 0:
                        print(f"\nProgress: Found {kept:,} document URLs out of {total_urls:,} total URLs processed...\n", flush=True)

                if total_urls % 500000 == 0:
                    print(f"\nDEBUG: Testing URL against pattern {DOC_EXT.pattern}")
                    print(f"URL: {url}")
                    print(f"Match result: {bool(DOC_EXT.search(url))}\n", flush=True)

    out.seek(0)

    # Always try to write local file first
    local_output = args.local_output
    print(f"\nWriting results to local file: {local_output}", flush=True)
    with open(local_output, "wb") as f:
        f.write(out.getvalue())
    print(f"Local file written successfully to: {local_output}")

    # Try Azure upload if requested
    if is_azure:
        try:
            print("\nUploading results to Azure blob...", flush=True)
            dst = BlobClient.from_blob_url(args.dst_sas_url)  # ensure defined in this scope
            out.seek(0)  # ensure pointer at start before upload
            dst.upload_blob(out, overwrite=True, content_type="text/tab-separated-values")
            print(f"Successfully uploaded to Azure: {args.dst_sas_url}")
        except Exception as e:
            print(f"\nWarning: Failed to upload to Azure blob: {str(e)}")
            print(f"Results are still available in local file: {local_output}")

    print(f"\nSummary:")
    print(f"- Processed {total_stmts_local:,} INSERT statements")
    print(f"- Scanned {total_urls:,} URLs")
    print(f"- Found {kept:,} document URLs ({(kept/total_urls*100):.2f}% of total URLs)")
    print("Complete!")

if __name__ == "__main__":
    main()
