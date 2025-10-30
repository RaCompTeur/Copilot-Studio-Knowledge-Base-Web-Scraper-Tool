import os
import asyncio
from playwright.async_api import async_playwright
from bs4 import BeautifulSoup
from docx import Document
from datetime import datetime
import os
import time
import re
import urllib.parse

# -----------------------------
# CONFIGURATION
# -----------------------------
OUTPUT_FILE = f"BU_Knowledge_QA_{datetime.now().strftime('%Y-%m-%d_%H-%M')}.docx"
URLS_FILE = "urls.txt"
WAIT_AFTER_LOAD = 2.5  # seconds to wait after page load
MAX_SENTENCES = 5      # limit content length (whole sentences)

# -----------------------------
# CLEAN UP EXTRACTED CONTENT
# -----------------------------
def clean_and_trim(text: str) -> str:
    """Clean text and trim to complete sentences."""
    text = " ".join(text.split())
    sentences = re.split(r'(?<=[.!?])\s+', text)
    trimmed = " ".join(sentences[:MAX_SENTENCES])
    return trimmed.strip()

# -----------------------------
# ACTIONABLE LINK FILTERS
# -----------------------------
KEEP_KEYWORDS = [
    "apply", "application", "register", "enquiry", "form",
    "login", "log in", "sign in", "portal", "account",
    "reset", "password", "book", "booking", "report",
    "submit", "contact", "support", "service"
]

DROP_KEYWORDS = [
    "click here", "read more", "learn more", "back to top",
    "more info", "find out more", "see more"
]

def is_actionable_link(text: str, href: str) -> bool:
    """Decide if a link should be kept based on anchor text and keywords."""
    t = text.lower().strip()
    if any(kw in t for kw in DROP_KEYWORDS):
        return False
    if any(kw in t for kw in KEEP_KEYWORDS):
        return True
    if href and href.startswith("http"):
        return True
    return False

# -----------------------------
# URL OVERRIDES (manual patches for known missing links)
# -----------------------------
OVERRIDE_LINKS = {
    "online enquiry form": "https://bournemouth-advocate.symplicity.com/care_report/index.php/pid750198?",
    "term dates": "https://www.bournemouth.ac.uk/students/academic-dates",
    "academic dates": "https://www.bournemouth.ac.uk/students/academic-dates",
    "reset your password": "https://mypassword.bournemouth.ac.uk/",
    "password reset": "https://mypassword.bournemouth.ac.uk/",
    "mycareerhub": "https://mycareerhub.bournemouth.ac.uk/",
    "careers hub": "https://mycareerhub.bournemouth.ac.uk/",
    "library search": "https://www1.bournemouth.ac.uk/library/search",
    "wellbeing referral": "https://bournemouth-advocate.symplicity.com/care_report/index.php/pid750200?",
    "additional learning support": "https://www.bournemouth.ac.uk/students/learning-support/additional-learning-support",
    "it service desk": "https://itservices.bournemouth.ac.uk/",
    "multi-factor authentication": "https://www.bournemouth.ac.uk/mfa"
}

# -----------------------------
# NORMALISE BROKEN URLS
# -----------------------------
def normalise_links(text: str) -> str:
    """Rewrite known broken URLs to correct ones, and clean SafeLinks."""
    # Fix broken term dates
    text = text.replace(
        "https://www.bournemouth.ac.uk/students/help-advice/term-dates",
        "https://www.bournemouth.ac.uk/students/academic-dates"
    )

    # Rewrite Microsoft SafeLinks back to clean URLs
    safelink_pattern = re.compile(r"https://[\w.-]*safelinks\.protection\.outlook\.com/.*[?&]url=([^&]+)")
    matches = safelink_pattern.findall(text)
    for match in matches:
        clean_url = urllib.parse.unquote(match)
        text = text.replace(match, clean_url)
        text = re.sub(safelink_pattern, clean_url, text)

    return text

# -----------------------------
# EXTRACT SECTIONS WITH FILTERED INLINE LINKS
# -----------------------------
def extract_sections(html: str):
    """Extract Q&A sections with inline Markdown links (filtered + overrides)."""
    soup = BeautifulSoup(html, "html.parser")

    for tag in soup(["script", "style", "noscript", "header", "footer", "nav", "aside"]):
        tag.extract()

    main = soup.find("main") or soup.find("section", {"class": "block-content-slices"}) or soup
    sections = []
    current_heading = None
    current_text = []

    for elem in main.find_all(["h2", "h3", "p", "li"]):
        if elem.name in ["h2", "h3"]:
            if current_heading and current_text:
                combined = " ".join(current_text)

                # Apply overrides (case-insensitive, partial match)
                for keyword, link in OVERRIDE_LINKS.items():
                    pattern = re.compile(re.escape(keyword), re.IGNORECASE)
                    combined = pattern.sub(f"[{keyword}]({link})", combined)

                # Normalise broken/safelink URLs
                combined = normalise_links(combined)

                sections.append((current_heading, combined))
                current_text = []
            current_heading = elem.get_text(strip=True)
        else:
            for a in elem.find_all("a"):
                href = a.get("href")
                text = a.get_text(strip=True)
                if href and is_actionable_link(text, href):
                    a.replace_with(f"[{text}]({href})")
                else:
                    a.replace_with(text)
            current_text.append(elem.get_text(" ", strip=True))

    if current_heading and current_text:
        combined = " ".join(current_text)

        # Apply overrides (case-insensitive, partial match)
        for keyword, link in OVERRIDE_LINKS.items():
            pattern = re.compile(re.escape(keyword), re.IGNORECASE)
            combined = pattern.sub(f"[{keyword}]({link})", combined)

        # Normalise broken/safelink URLs
        combined = normalise_links(combined)

        sections.append((current_heading, combined))

    return sections

# -----------------------------
# SCRAPE A SINGLE PAGE
# -----------------------------
async def scrape_page(page, url: str):
    try:
        await page.goto(url, wait_until="domcontentloaded", timeout=120_000)
        await asyncio.sleep(WAIT_AFTER_LOAD)

        html = await page.content()
        sections = extract_sections(html)

        if not sections:
            return [(f"General information from {url}", "[No meaningful content extracted]")]
        return sections

    except Exception as e:
        print(f"❌ Failed to scrape {url}: {e}")
        return [(f"Error scraping {url}", f"[Failed: {e}")]  # ✅ fixed line

# -----------------------------
# SCRAPE ALL PAGES
# -----------------------------
async def scrape_all(urls: list[str]):
    print(f"🔍 Starting scrape of {len(urls)} URLs...")
    data = []

    async with async_playwright() as p:
        browser = await p.chromium.launch(
            headless=False,
            args=["--disable-blink-features=AutomationControlled"]
        )

        context = await browser.new_context(
            viewport={"width": 1280, "height": 800},
            user_agent="Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                       "AppleWebKit/537.36 (KHTML, like Gecko) "
                       "Chrome/115.0.0.0 Safari/537.36",
            java_script_enabled=True
        )

        page = await context.new_page()

        successful, failed = 0, 0

        for i, url in enumerate(urls, start=1):
            print(f"🔍 Scraping {i}/{len(urls)}: {url}")
            sections = await scrape_page(page, url)

            for heading, content in sections:
                if content.startswith("[Failed"):
                    failed += 1
                else:
                    successful += 1
                data.append((url, heading, content))

            time.sleep(1.5)

        await browser.close()

    print(f"\n✅ Done! Saved to '{OUTPUT_FILE}'")
    print(f"   ✔ Successful: {successful} | ❌ Failed: {failed}")
    return data

# -----------------------------
# SAVE RESULTS TO WORD DOC (Q&A)
# -----------------------------
def save_to_word(data: list[tuple[str, str, str]]):
    document = Document()
    document.add_heading("BU Knowledge Base (Q&A Format)", level=1)
    document.add_paragraph(f"Generated: {datetime.now().strftime('%Y-%m-%d %H:%M')}")
    document.add_paragraph()

    for url, heading, content in data:
        cleaned = clean_and_trim(content)
        document.add_paragraph(f"Q: {heading} ({url})", style="Heading 2")
        document.add_paragraph("A:", style="Heading 3")
        document.add_paragraph(cleaned)
        document.add_paragraph("-" * 60)

    document.save(OUTPUT_FILE)

# -----------------------------
# MAIN
# -----------------------------
async def main():
    if not os.path.exists(URLS_FILE):
        print(f"❌ Missing {URLS_FILE}! Please create it and add your URLs.")
        return

    with open(URLS_FILE, "r", encoding="utf-8") as f:
        urls = [line.strip() for line in f if line.strip()]

    data = await scrape_all(urls)
    save_to_word(data)

if __name__ == "__main__":
    asyncio.run(main())
