"""
Playwright-based Elementor scraper.
Reads URLs from elementor_urls.txt, scrapes each via a HEADED Chromium
(so InfinityFree's anti-bot lets us through), and writes the structured
result to elementor_pages.json.

Per page we extract:
  - <title>
  - h1/h2/h3 text
  - Elementor heading widget text (the WP page's actual H1/H2 are often
    inside elementor-widget-heading divs, not raw h1 tags)
  - Image filenames and alt text
  - Button labels
  - All visible text that appears BEFORE the global nav menu (page-specific zone)
  - meta description

Run:  python scrape_elementor_playwright.py
"""

import asyncio
import json
import re
import sys
from pathlib import Path
from urllib.parse import urlparse

from playwright.async_api import async_playwright

# Force UTF-8 on Windows stdout so f-strings with non-ASCII URLs don't crash
# with UnicodeEncodeError under cp1252 (default Windows console codepage).
if sys.platform == "win32":
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
        sys.stderr.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass

WORK = Path(r"C:\Users\shiva\FigmaURL")
URLS_FILE = WORK / "elementor_urls.txt"
OUT_FILE = WORK / "elementor_pages.json"
TIMEOUT_MS = 45_000
PER_PAGE_DELAY_S = 1.5
HEADLESS = False  # InfinityFree often blocks headless; headed is safer

NAV_DROP_REGEX = re.compile(r"^(home|about|parents|skip to content|main menu|menu|close)$", re.I)


def is_meaningful_text(s: str) -> bool:
    s = (s or "").strip()
    if len(s) < 3 or len(s) > 800:
        return False
    if NAV_DROP_REGEX.fullmatch(s):
        return False
    if re.fullmatch(r"\d{1,3}", s):
        return False
    return True


async def scrape_one(page, url: str) -> dict:
    print(f"  navigating to {url}")
    try:
        resp = await page.goto(url, wait_until="domcontentloaded", timeout=TIMEOUT_MS)
        status = resp.status if resp else None
        if status and status >= 400:
            return {"url": url, "error": f"HTTP {status}", "title": None}
    except Exception as e:
        return {"url": url, "error": f"goto: {type(e).__name__}: {e}"}

    # Let Elementor's lazy JS finish rendering
    try:
        await page.wait_for_load_state("networkidle", timeout=12_000)
    except Exception:
        pass
    await page.wait_for_timeout(1500)

    # Title
    title_raw = await page.title()
    title = re.sub(r"\s*[-|]\s*Medkids_Staging\s*$", "", (title_raw or "").strip())

    # Meta description (use eval_on_selector with no-match returning null)
    try:
        meta = await page.eval_on_selector(
            'meta[name="description"]', 'el => el ? el.content : null'
        )
    except Exception:
        meta = None

    # h1/h2/h3 text from raw tags
    headings_raw = await page.eval_on_selector_all(
        "h1,h2,h3",
        "els => els.map(e => (e.innerText || '').trim()).filter(s => s.length)"
    )

    # Elementor heading widget text (often the REAL on-page headings)
    elementor_headings = await page.eval_on_selector_all(
        ".elementor-widget-heading .elementor-heading-title, .elementor-heading-title",
        "els => els.map(e => (e.innerText || '').trim()).filter(s => s.length)"
    )

    # Image src filenames + alt
    imgs = await page.eval_on_selector_all(
        "img",
        """els => els.map(e => ({
            src: (e.currentSrc || e.src || '').split('?')[0].split('/').pop() || '',
            alt: (e.alt || '').trim(),
            w: e.naturalWidth || 0, h: e.naturalHeight || 0
        }))"""
    )
    image_filenames = []
    image_alts = []
    for im in imgs:
        fn = im.get("src", "")
        if fn and re.search(r"\.(png|jpg|jpeg|gif|webp|svg)$", fn, re.I):
            if not re.search(r"(?i)logo|loader|spinner|placeholder|sprite|favicon|^\d+x\d+", fn):
                image_filenames.append(fn)
        if im.get("alt") and len(im["alt"]) > 2:
            image_alts.append(im["alt"])
    image_filenames = list(dict.fromkeys(image_filenames))[:60]
    image_alts = list(dict.fromkeys(image_alts))[:40]

    # Buttons
    btns = await page.eval_on_selector_all(
        "button, .elementor-button-text, a.elementor-button",
        "els => els.map(e => (e.innerText || '').trim()).filter(s => s.length && s.length < 80)"
    )

    # Page-specific text: everything inside the main Elementor section, before any <nav>
    body_text = await page.evaluate(
        """() => {
            // Prefer the elementor main wrapper, fall back to body
            const root = document.querySelector('main, .elementor, #content, body');
            if (!root) return '';
            const navs = Array.from(root.querySelectorAll('nav'));
            // Mark nav subtrees so we can skip them
            const skip = new WeakSet();
            for (const n of navs) {
                const stack = [n];
                while (stack.length) {
                    const x = stack.pop();
                    skip.add(x);
                    for (const c of x.children) stack.push(c);
                }
            }
            const out = [];
            function walk(node) {
                if (skip.has(node)) return;
                if (node.nodeType === 3) {
                    const t = node.nodeValue.trim();
                    if (t) out.push(t);
                } else if (node.nodeType === 1) {
                    const tag = node.tagName.toLowerCase();
                    if (['script','style','noscript'].includes(tag)) return;
                    for (const c of node.childNodes) walk(c);
                }
            }
            walk(root);
            return out.join(' | ');
        }"""
    )
    body_segments = [s.strip() for s in (body_text or "").split("|")]
    visible_text = list(dict.fromkeys(s for s in body_segments if is_meaningful_text(s)))[:60]

    headings_clean = list(dict.fromkeys(
        h.strip() for h in (headings_raw + elementor_headings) if is_meaningful_text(h)
    ))[:30]

    return {
        "url": url,
        "title_raw": title_raw,
        "title": title,
        "meta_description": meta,
        "headings": headings_clean,
        "image_filenames": image_filenames,
        "image_alts": image_alts,
        "buttons": list(dict.fromkeys(b.strip() for b in btns))[:25],
        "visible_text": visible_text,
    }


async def main():
    if not URLS_FILE.exists():
        print(f"ERROR: {URLS_FILE} not found. Paste URLs into that file (one per line) first.")
        sys.exit(1)
    # encoding="utf-8-sig" silently strips a leading BOM if present
    urls = [u.strip() for u in URLS_FILE.read_text(encoding="utf-8-sig").splitlines() if u.strip() and not u.startswith("#")]
    # Also strip stray BOM characters anywhere in the line (defensive)
    urls = [u.replace("﻿", "") for u in urls]
    print(f"Found {len(urls)} URLs to scrape")
    if not urls:
        print("No URLs found.")
        sys.exit(1)

    results = []
    async with async_playwright() as pw:
        # InfinityFree blocks many automation patterns. Headed browser, real-ish UA.
        browser = await pw.chromium.launch(
            headless=HEADLESS,
            args=["--disable-blink-features=AutomationControlled"],
        )
        context = await browser.new_context(
            user_agent="Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/127.0.0.0 Safari/537.36",
            viewport={"width": 1366, "height": 900},
            extra_http_headers={
                "Accept-Language": "en-US,en;q=0.9",
                "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
            },
        )
        # Hide the navigator.webdriver = true flag
        await context.add_init_script(
            "Object.defineProperty(navigator, 'webdriver', { get: () => undefined });"
        )

        page = await context.new_page()
        for i, url in enumerate(urls, 1):
            print(f"\n[{i}/{len(urls)}] {url}")
            try:
                rec = await scrape_one(page, url)
            except Exception as e:
                rec = {"url": url, "error": f"unhandled: {type(e).__name__}: {e}"}
            # Pretty print summary
            if rec.get("error"):
                print(f"  FAIL: {rec['error']}")
            else:
                print(f"  OK  title={rec['title']!r}  headings={len(rec['headings'])}  imgs={len(rec['image_filenames'])}  body_segs={len(rec['visible_text'])}")
            results.append(rec)
            # Save incrementally so a crash doesn't lose progress
            OUT_FILE.write_text(json.dumps(results, indent=2, ensure_ascii=False), encoding="utf-8")
            await page.wait_for_timeout(int(PER_PAGE_DELAY_S * 1000))

        await context.close()
        await browser.close()

    print(f"\nWrote {OUT_FILE} with {len(results)} entries")
    n_ok = sum(1 for r in results if not r.get("error"))
    print(f"OK: {n_ok}  FAIL: {len(results) - n_ok}")


if __name__ == "__main__":
    asyncio.run(main())
