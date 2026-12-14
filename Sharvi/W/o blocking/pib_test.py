"""
Quick check of what PIB sends back for ONE press release, by each route the scraper uses.
Run from the 'o blocking' folder:   py -3.15 pib_test.py
Paste the whole output back to Claude.
"""
import re
import time

import requests
import trafilatura

PRID = "2132482"   # a 29 May 2025 Environment Ministry release that the first scrape found
URLS = {
    "main page (requests)": f"https://www.pib.gov.in/PressReleaseDetail.aspx?PRID={PRID}&reg=48&lang=1",
    "iframe page (requests)": f"https://pib.gov.in/PressReleaseIframePage.aspx?PRID={PRID}",
    "mobile page (requests)": f"https://pib.gov.in/PressReleseDetailm.aspx?PRID={PRID}",
}
UA = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
                    "(KHTML, like Gecko) Chrome/131.0 Safari/537.36 Edg/131.0", "Accept-Language": "en"}


def report(name, html, status="", secs=0.0):
    html2 = re.sub(r"(?is)<noscript\b.*?</noscript>", " ", html)
    text = trafilatura.extract(html2) or ""
    title = re.search(r"(?is)<title[^>]*>(.*?)</title>", html)
    print(f"\n=== {name}  status={status}  {secs:.1f}s  html={len(html):,} chars  text={len(text.split())} words")
    print("title:", (title.group(1).strip()[:100] if title else "-"))
    print("JS warning in text:", bool(re.search(r"javascript must be enabled", text, re.I)))
    print("start of text:", text[:300].replace("\n", " "))


for name, url in URLS.items():
    t = time.time()
    try:
        r = requests.get(url, headers=UA, timeout=30)
        report(name, r.text, r.status_code, time.time() - t)
    except Exception as e:
        print(f"\n=== {name}  FAILED after {time.time() - t:.1f}s: {type(e).__name__}: {e}"[:400])

try:
    from playwright.sync_api import sync_playwright
    with sync_playwright() as pw:
        b = pw.chromium.launch(channel="msedge", headless=False)
        p = b.new_page()
        url = URLS["main page (requests)"]
        t = time.time()
        p.goto(url, wait_until="domcontentloaded", timeout=60000)
        for i in range(30):          # watch the page for up to 30 seconds
            n = p.evaluate("() => document.body ? document.body.innerText.length : 0")
            if n > 800:
                break
            p.wait_for_timeout(1000)
        report("main page (Edge browser)", p.content(), f"innerText={n}", time.time() - t)
        b.close()
except Exception as e:
    print(f"\n=== Edge browser FAILED: {type(e).__name__}: {e}"[:600])
