import re
import csv
import urllib.parse
import requests
from docx import Document
from time import sleep

# ----------------------------
# CONFIG
# ----------------------------
INPUT_DOCX = "BU_Knowledge_QA_2025-09-18_11-06.docx"   # <-- KB doc filename
OUTPUT_CSV = "broken_links_report.csv"
TIMEOUT = 8
RETRIES = 3

UA = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
      "(KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36")

# ----------------------------
# HELPERS
# ----------------------------
def decode_safelink(url: str) -> str:
    m = re.search(r"safelinks\.protection\.outlook\.com/.*[?&]url=([^&]+)", url, re.I)
    if m:
        return urllib.parse.unquote(m.group(1))
    return url

def normalise(url: str) -> str:
    u = decode_safelink(url.strip().strip(").,;!?\"'"))
    if u.lower() == "https://www.bournemouth.ac.uk/students/help-advice/term-dates":
        return "https://www.bournemouth.ac.uk/students/academic-dates"
    return u

def extract_urls_from_docx(path: str):
    doc = Document(path)
    urls = set()

    # regex for http(s)
    pattern = re.compile(r"https?://[^\s\)\]]+", re.I)
    for p in doc.paragraphs:
        for m in pattern.findall(p.text):
            urls.add(normalise(m))

    for rel in doc.part.rels.values():
        if rel.reltype.endswith("/hyperlink") and rel.target_ref.startswith(("http://", "https://")):
            urls.add(normalise(rel.target_ref))

    # Only keep Bournemouth Uni pages
    urls = {u for u in urls if u.startswith("https://www.bournemouth.ac.uk")}
    return sorted(urls)

def check_url(url: str):
    """Check if a URL is alive. Retry up to RETRIES. Return status, note, and final URL."""
    last_status, last_note, final_url = None, None, url
    for attempt in range(RETRIES):
        try:
            # HEAD first
            r = requests.head(url, allow_redirects=True, timeout=TIMEOUT,
                              headers={"User-Agent": UA})
            final_url = r.url
            if 200 <= r.status_code < 400:
                return r.status_code, "OK (HEAD)", final_url

            # Fallback GET
            r = requests.get(url, allow_redirects=True, timeout=TIMEOUT,
                             headers={"User-Agent": UA}, stream=True)
            final_url = r.url
            r.close()
            if 200 <= r.status_code < 400:
                return r.status_code, "OK (GET)", final_url

            # Restricted (exists but gated)
            if r.status_code in (401, 403):
                return r.status_code, "Restricted (alive but gated)", final_url

            last_status, last_note = r.status_code, "Bad status after GET"
        except requests.RequestException as e:
            last_status, last_note = "Error", str(e)

        sleep(0.5)  # small pause between retries

    return last_status, last_note, final_url

# ----------------------------
# MAIN
# ----------------------------
def main():
    print(f"📑 Reading URLs from: {INPUT_DOCX}")
    urls = extract_urls_from_docx(INPUT_DOCX)
    print(f"🔍 Found {len(urls)} BU URLs to check.\n")

    checked = {}
    broken = []

    for i, url in enumerate(urls, start=1):
        if url in checked:
            status, note, final_url = checked[url]
        else:
            status, note, final_url = check_url(url)
            checked[url] = (status, note, final_url)

        print(f"[{i}/{len(urls)}] {url} -> {status} ({note}) [final: {final_url}]")

        if status in ("Error",) or (isinstance(status, int) and status in (404, 410)):
            broken.append({"url": url, "status": status, "note": note, "final_url": final_url})

    with open(OUTPUT_CSV, "w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=["url", "status", "note", "final_url"])
        writer.writeheader()
        writer.writerows(broken)

    print("\n======== SUMMARY ========")
    print(f"Total BU URLs checked: {len(urls)}")
    print(f"Genuinely broken BU links: {len(broken)}")
    print(f"📂 Report: {OUTPUT_CSV}")

if __name__ == "__main__":
    main()
