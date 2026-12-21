import csv
import os
import re
import sys
from collections import deque
from urllib.parse import urlsplit, urlunsplit

from playwright.sync_api import sync_playwright

SKIP_EXT = (".jpg", ".jpeg", ".png", ".gif", ".webp", ".svg", ".ico", ".css",
            ".js", ".json", ".xml", ".pdf", ".zip", ".mp4", ".woff", ".woff2")
OUT = "links.csv"


def clean(url):
    """Normalize a URL so the same page is only counted once."""
    p = urlsplit(url.strip())
    if p.scheme not in ("http", "https") or not p.netloc:
        return None
    path = p.path.rstrip("/")
    if path.lower().endswith(SKIP_EXT):
        return None
    return urlunsplit((p.scheme, p.netloc.lower(), path, p.query, ""))


def key(url):
    """host + path + query, without scheme or www."""
    p = urlsplit(url)
    host = p.netloc.lower().removeprefix("www.")
    return host + p.path.rstrip("/") + (f"?{p.query}" if p.query else "")


def with_scheme(text):
    return text if "://" in text else "https://" + text


def matches(url, link_filter):
    """True only for links UNDER the filter, e.g. foodiesposts.com/xxx."""
    want = key(with_scheme(link_filter)).rstrip("/")
    got = key(url)
    return got.startswith(want + "/") or got.startswith(want + "?")


def hrefs(page):
    return page.eval_on_selector_all("a[href]", "els => els.map(e => e.href)")


def cards(page, selector):
    """Read (url, name, id, image) from goToNetwork('url', 'name', 'id') cards."""
    raw = page.eval_on_selector_all(selector, """els => els.map(e => [
        e.getAttribute('onclick') || '',
        e.querySelector('img') ? e.querySelector('img').src : ''])""")
    result = []
    for onclick, image in raw:
        if "goToNetwork" not in onclick:
            continue
        args = re.findall(r"'((?:\\.|[^'\\])*)'", onclick)
        if args:
            args += ["", ""]
            result.append((args[0], args[1], args[2], image))
    return result


def main():
    start = clean(with_scheme(os.environ["START_URL"].strip()))
    if not start:
        sys.exit("Invalid start URL")
    link_filter = os.environ.get("LINK_FILTER", "").strip() or urlsplit(start).netloc
    target = int(os.environ.get("TARGET") or 10)
    max_pages = int(os.environ.get("MAX_PAGES") or 50)
    if target < 1 or max_pages < 1:
        sys.exit("target and max_pages must be 1 or more")
    site = key(start).split("/")[0].split("?")[0]

    selector = os.environ.get("CARD_SELECTOR", "").strip()
    found = {}                      # key -> (url, found_on)
    queue, seen = deque([start]), {key(start)}
    visited = 0

    with open(OUT, "w", newline="", encoding="utf-8") as f, sync_playwright() as pw:
        writer = csv.writer(f)
        writer.writerow(["no", "link", "name", "id", "image", "found_on"])
        browser = pw.chromium.launch()
        page = browser.new_page(viewport={"width": 1366, "height": 900})

        def save(url, source, name="", wid="", image=""):
            k = key(url)
            if (len(found) < target and k not in found
                    and k != key(start) and matches(url, link_filter)):
                found[k] = url
                writer.writerow([len(found), url, name, wid, image, source])
                f.flush()
                print(f"[{len(found)}/{target}] {url}", flush=True)

        def items():
            return cards(page, selector) if selector else hrefs(page)

        def collect(source):
            if selector:
                for raw, name, wid, image in cards(page, selector):
                    url = clean(raw)
                    if url:
                        save(url, source, name, wid, image)
            for raw in hrefs(page):
                url = clean(raw)
                if not url:
                    continue
                k = key(url)
                # queue same-site pages to crawl later
                if k.split("/")[0].split("?")[0] == site and k not in seen:
                    seen.add(k)
                    queue.append(url)
                if not selector:
                    save(url, source)

        while queue and len(found) < target and visited < max_pages:
            current = queue.popleft()
            visited += 1
            print(f"--- page {visited}: {current}", flush=True)
            try:
                resp = page.goto(current, wait_until="domcontentloaded", timeout=45000)
                if resp and resp.status >= 400:
                    print(f"HTTP {resp.status}, skipping")
                    continue
                page.wait_for_timeout(3000)
                # scroll / "load more" until nothing new shows up
                stale, last = 0, -1
                for _ in range(100):
                    collect(current)
                    if len(found) >= target:
                        break
                    count = len(set(items()))
                    stale = stale + 1 if count == last else 0
                    last = count
                    if stale >= 3:
                        break
                    page.mouse.wheel(0, 5000)
                    more = page.locator("button:has-text('Load more'), button:has-text('Show more')")
                    if more.count() and more.first.is_visible():
                        more.first.click(timeout=3000)
                    page.wait_for_timeout(1500)
            except Exception as e:
                print(f"Error on {current}: {e}")

        browser.close()

    print(f"Done: {len(found)}/{target} links from {visited} pages -> {OUT}")
    if not found:
        sys.exit("No matching links found (check the filter, or the site may block GitHub IPs)")


if __name__ == "__main__":
    main()
