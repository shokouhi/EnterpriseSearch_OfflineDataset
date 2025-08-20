# join_pages.py
import io, gzip, argparse, urllib.parse, sqlite3, os, tempfile
from azure.storage.blob import BlobClient

def chunk_reader(it):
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

def iter_insert_rows_page(text_stream: io.TextIOBase):
    ins = False; buf=[]
    for line in text_stream:
        if not ins and line.lstrip().upper().startswith("INSERT INTO"):
            ins=True; buf=[line]
            if ";" in line: yield "".join(buf); buf=[]; ins=False
        elif ins:
            buf.append(line)
            if ";" in line: yield "".join(buf); buf=[]; ins=False

def parse_values_page(stmt: str):
    # Values are: (page_id,page_namespace,page_title, ...)
    s = stmt.split("VALUES",1)[1].strip()
    if s.endswith(";"): s=s[:-1]
    if s.startswith("("): s=s[1:]
    if s.endswith(")"): s=s[:-1]
    for p in s.split("),("):
        # page_id (int), namespace (int), title (quoted)
        # quick parse: first int, second int, then quoted title
        i = p.split(",",2)
        if len(i)<3: continue
        try:
            pid = int(i[0].strip())
            ns  = int(i[1].strip())
        except: 
            continue
        # find first quoted string (title)
        import re
        mtitle = re.search(r"'((?:\\'|[^'])*)'", p)
        if not mtitle: continue
        title = mtitle.group(1).replace("\\'", "'")
        yield pid, ns, title

def main():
    ap = argparse.ArgumentParser("Join externallinks_docs.tsv with page.sql.gz to attach titles and build article URLs")
    ap.add_argument("--page-sql-gz", required=True)      # SAS to page.sql.gz (read)
    ap.add_argument("--links-tsv", required=True)        # SAS to externallinks_docs.tsv (read)
    ap.add_argument("--dst-sas-url", required=True)      # write TSV: page_id, title, article_url, link_url
    args = ap.parse_args()

    # Create a temporary SQLite database
    with tempfile.NamedTemporaryFile(delete=False, suffix='.db') as temp_db:
        db_path = temp_db.name
    
    print("Creating temporary database...", flush=True)
    conn = sqlite3.connect(db_path)
    c = conn.cursor()
    c.execute('''CREATE TABLE pages 
                 (page_id INTEGER PRIMARY KEY, namespace INTEGER, title TEXT)''')
    conn.commit()

    # Process page data in chunks and store in SQLite
    print("Processing page data...", flush=True)
    pblob = BlobClient.from_blob_url(args.page_sql_gz).download_blob(max_concurrency=4)
    with gzip.GzipFile(fileobj=chunk_reader(pblob.chunks()), mode="rb") as gz:
        text = io.TextIOWrapper(gz, encoding="utf-8", errors="ignore", newline="")
        batch = []
        for stmt in iter_insert_rows_page(text):
            for pid, ns, title in parse_values_page(stmt):
                batch.append((pid, ns, title))
                if len(batch) >= 10000:
                    c.executemany('INSERT INTO pages VALUES (?,?,?)', batch)
                    conn.commit()
                    batch = []
                    print(".", end="", flush=True)
        if batch:  # Insert remaining records
            c.executemany('INSERT INTO pages VALUES (?,?,?)', batch)
            conn.commit()
    print("\nFinished processing page data", flush=True)

    # Create index for faster lookups
    print("Creating index...", flush=True)
    c.execute('CREATE INDEX idx_page_id ON pages(page_id)')
    conn.commit()

    # Process links and join with page data
    print("Processing links and joining with page data...", flush=True)
    out = io.BytesIO()
    lblob = BlobClient.from_blob_url(args.links_tsv).download_blob(max_concurrency=4)
    links_data = lblob.readall().decode("utf-8", "ignore").splitlines()
    kept = 0
    total = 0
    
    for line in links_data:
        total += 1
        if total % 1000 == 0:
            print(f"Processed {total:,} links, kept {kept:,}", flush=True)
            
        if not line.strip(): continue
        pid_s, url = line.split("\t",1)
        pid = int(pid_s)
        
        # Query the database for this page
        c.execute('SELECT namespace, title FROM pages WHERE page_id = ?', (pid,))
        row = c.fetchone()
        if not row: continue
        
        ns, title = row
        if ns != 0:  # keep only mainspace
            continue
            
        # Build canonical article URL
        art_title = title.replace(" ", "_")
        art_url = "https://en.wikipedia.org/wiki/" + urllib.parse.quote(art_title, safe="()/:%_#?=&+!~,;-")
        out.write(f"{pid}\t{title}\t{art_url}\t{url}\n".encode("utf-8"))
        kept += 1

    # Upload results
    print("\nUploading results...", flush=True)
    dst = BlobClient.from_blob_url(args.dst_sas_url)
    out.seek(0)
    dst.upload_blob(out, overwrite=True, content_type="text/tab-separated-values")
    
    # Cleanup
    conn.close()
    os.unlink(db_path)
    
    print(f"Joined {kept:,} rows out of {total:,} input links")

if __name__ == "__main__":
    main()
