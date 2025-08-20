import argparse, os, sys, shutil, tempfile, subprocess
from concurrent.futures import ThreadPoolExecutor, as_completed, wait, FIRST_COMPLETED
from urllib.parse import unquote
from azure.storage.blob import BlobServiceClient, ContentSettings

def connect_azure(connection_string, account_url, sas_token):
    if connection_string:
        return BlobServiceClient.from_connection_string(connection_string)
    if account_url and sas_token:
        return BlobServiceClient(account_url=account_url, credential=sas_token)
    return BlobServiceClient.from_connection_string(conn_str=None)

def upload_file(container_client, blob_path, local_path):
    with open(local_path, "rb") as f:
        container_client.get_blob_client(blob_path).upload_blob(f, overwrite=True)

def tsv_lines_from_blob(container_client, blob_path):
    dler = container_client.get_blob_client(blob_path).download_blob()
    buf = b""
    for chunk in dler.chunks():
        buf += chunk
        while True:
            i = buf.find(b"\n")
            if i < 0: break
            line = buf[:i].decode("utf-8", errors="replace").rstrip("\r")
            buf = buf[i+1:]
            if line.strip(): yield line
    if buf: yield buf.decode("utf-8", errors="replace")

def parse_row(line: str):
    parts = line.split("\t")
    if len(parts) < 4: return None
    id_str = parts[0].strip()
    if not id_str or id_str.lower() in ("id","curid","#"): return None
    return id_str, parts[1].strip(), parts[2].strip(), parts[3].strip()

def which(name): 
    return shutil.which(name) or shutil.which(name + ".exe")

def fetch_one(url: str, outdir: str, ua: str, timeout: int, tries: int):
    os.makedirs(outdir, exist_ok=True)
    # Empty the dir so the new file is obvious
    for root, dirs, files in os.walk(outdir):
        for fn in files: os.remove(os.path.join(root, fn))
        for dn in dirs: shutil.rmtree(os.path.join(root, dn))

    wget = which("wget")
    curl = which("curl")
    if wget:
        cmd = [wget, "--content-disposition", "--trust-server-names",
               "--tries", str(tries), "--timeout", str(timeout),
               "--no-verbose", "--user-agent", ua, "-P", outdir, url]
        proc = subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True)
    elif curl:
        cmd = [curl, "-L", "-J", "-O", "--retry", str(tries),
               "--max-time", str(timeout), "-A", ua, url]
        proc = subprocess.run(cmd, cwd=outdir, stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True)
    else:
        raise RuntimeError("Install wget (or curl) on PATH.")

    # Even on nonzero exit, see if a file landed
    saved = []
    for root, _, files in os.walk(outdir):
        for fn in files: saved.append(os.path.join(root, fn))
    if not saved: return None
    saved.sort(key=lambda p: os.path.getsize(p), reverse=True)
    return saved[0]

def process_row(container, wiki_prefix, doc_prefix, ua, timeout, tries, row):
    row_id, _title, wiki_url, page_url = row
    wiki_ok = doc_ok = 0

    # wiki
    try:
        with tempfile.TemporaryDirectory(prefix=f"wiki_{row_id}_") as td:
            path = fetch_one(wiki_url, td, ua, timeout, tries)
            if path:
                dest = f"{wiki_prefix}{row_id}_{os.path.basename(path)}.html"
                upload_file(container, dest, path)
                wiki_ok = 1
            else:
                print(f"[W] no wiki file id={row_id} url={wiki_url}", file=sys.stderr)
    except Exception as e:
        print(f"[W] wiki fetch id={row_id}: {e}", file=sys.stderr)

    # doc
    try:
        with tempfile.TemporaryDirectory(prefix=f"doc_{row_id}_") as td:
            path = fetch_one(page_url, td, ua, timeout, tries)
            if path:
                dest = f"{doc_prefix}{row_id}_{os.path.basename(path)}"
                upload_file(container, dest, path)
                doc_ok = 1
            else:
                print(f"[W] no doc file id={row_id} url={page_url}", file=sys.stderr)
    except Exception as e:
        print(f"[W] doc fetch id={row_id}: {e}", file=sys.stderr)

    return wiki_ok, doc_ok

def main():
    ap = argparse.ArgumentParser(description="Parallel wget/curl downloader with id_ prefix upload to Azure.")
    ap.add_argument("--connection-string")
    ap.add_argument("--account-url")
    ap.add_argument("--sas-token")
    ap.add_argument("--container", required=True)
    ap.add_argument("--input-blob", required=True)
    ap.add_argument("--wiki-prefix", default="wiki_urls/")
    ap.add_argument("--doc-prefix",  default="doc_urls/")
    ap.add_argument("--timeout", type=int, default=3)   # speed: lower default
    ap.add_argument("--tries", type=int, default=1)      # speed: fewer retries
    ap.add_argument("--workers", type=int, default=16)   # set 24/32 on bigger VMs
    ap.add_argument("--user-agent", default="Mozilla/5.0 (compatible; SoYou-WgetBot/1.0)")
    args = ap.parse_args()

    bsc = connect_azure(args.connection_string, args.account_url, args.sas_token)
    container = bsc.get_container_client(args.container)

    rows = (parse_row(l) for l in tsv_lines_from_blob(container, args.input_blob))
    rows = [r for r in rows if r]  # materialize; simple and fine for subsampled sets

    wiki_ok = doc_ok = 0
    with ThreadPoolExecutor(max_workers=args.workers) as ex:
        futures = [ex.submit(process_row, container, args.wiki_prefix, args.doc_prefix,
                             args.user_agent, args.timeout, args.tries, r) for r in rows]
        for i, fut in enumerate(as_completed(futures), 1):
            w, d = fut.result()
            wiki_ok += w; doc_ok += d
            if i % 50 == 0:
                print(f"[I] done={i}/{len(futures)} wiki_ok={wiki_ok} doc_ok={doc_ok}", file=sys.stderr, flush=True)

    print(f"[DONE] rows={len(rows)} wiki_ok={wiki_ok} doc_ok={doc_ok}", file=sys.stderr)

if __name__ == "__main__":
    main()
