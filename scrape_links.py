import csv
import hashlib
import json
import os
import re
import subprocess
import sys
import time
from collections import deque
from urllib.parse import parse_qsl, urlencode, urlsplit, urlunsplit

SKIP_EXT = (".jpg", ".jpeg", ".png", ".gif", ".webp", ".svg", ".ico", ".css",
            ".js", ".json", ".xml", ".pdf", ".zip", ".mp4", ".woff", ".woff2")
TRACKING = ("fbclid", "gclid", "igshid", "mc_cid", "mc_eid")
DATA = "data"
OUT = os.path.join(DATA, "links.csv")       # one list for all runs, never overwritten
HEADER = ["no", "link", "name", "id", "image", "found_on"]
CHECKPOINT_SECONDS = 600                    # push progress to GitHub this often


def clean(url):
    """Normalize a URL so the same page is only counted once."""
    p = urlsplit(url.strip())
    if p.scheme not in ("http", "https") or not p.netloc:
        return None
    path = p.path.rstrip("/")
    if path.lower().endswith(SKIP_EXT):
        return None
    pairs = parse_qsl(p.query, keep_blank_values=True)
    kept = [(k, v) for k, v in pairs
            if not k.lower().startswith("utm_") and k.lower() not in TRACKING]
    query = p.query if kept == pairs else urlencode(kept)
    return urlunsplit((p.scheme, p.netloc.lower(), path, query, ""))


def key(url):
    """host + path + query, without scheme or www."""
    p = urlsplit(url)
    host = p.netloc.lower().removeprefix("www.")
    query = "&".join(sorted(p.query.split("&"))) if p.query else ""
    return host + p.path.rstrip("/") + (f"?{query}" if query else "")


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


def load_links():
    """Keys of every link saved by earlier runs."""
    if not os.path.exists(OUT):
        return set()
    with open(OUT, newline="", encoding="utf-8") as f:
        return {key(row["link"]) for row in csv.DictReader(f) if row.get("link")}


def open_links():
    """Open the CSV for appending."""
    new = not os.path.exists(OUT) or os.path.getsize(OUT) == 0
    if not new:
        with open(OUT, "rb+") as f:         # repair a last line cut off by a kill
            f.seek(-1, os.SEEK_END)
            if f.read(1) != b"\n":
                f.write(b"\r\n")
    f = open(OUT, "a", newline="", encoding="utf-8")
    if new:
        csv.writer(f).writerow(HEADER)
        f.flush()
    return f


def write_state(path, queue, seen, fails):
    with open(path + ".tmp", "w", encoding="utf-8") as f:
        json.dump({"queue": list(queue), "seen": sorted(seen), "fails": fails}, f)
    os.replace(path + ".tmp", path)         # atomic: never leaves half a file


def push_progress():
    """Commit data/ and push it, so the next run can continue from here."""
    def git(*args, check=True):
        return subprocess.run(["git", *args], check=check).returncode

    git("config", "user.name", "github-actions[bot]")
    git("config", "user.email", "41898282+github-actions[bot]@users.noreply.github.com")
    for name in os.listdir(DATA):
        if name.endswith(".tmp"):
            os.remove(os.path.join(DATA, name))
    if os.listdir(DATA):
        git("add", "-A", "--", DATA)
    if git("diff", "--cached", "--quiet", check=False):
        git("commit", "-m", "Save scraping progress [skip ci]")
    git("pull", "--rebase", "--autostash")
    git("push")


def set_output(**values):
    path = os.environ.get("GITHUB_OUTPUT")
    if path:
        with open(path, "a", encoding="utf-8") as f:
            f.writelines(f"{k}={v}\n" for k, v in values.items())


def main():
    from playwright.sync_api import sync_playwright

    start = clean(with_scheme(os.environ["START_URL"].strip()))
    if not start:
        sys.exit("Invalid start URL")
    link_filter = os.environ.get("LINK_FILTER", "").strip() or urlsplit(start).netloc
    selector = os.environ.get("CARD_SELECTOR", "").strip()
    text = os.environ.get("TARGET", "").strip()
    target = int(text) if text else None    # None = collect everything
    if target is not None and target < 1:
        sys.exit("target must be empty (all links) or 1 or more")
    deadline = time.time() + 60 * float(os.environ.get("TIME_LIMIT_MIN") or 300)
    site = key(start).split("/")[0].split("?")[0]

    os.makedirs(DATA, exist_ok=True)
    found = load_links()
    before = len(found)

    # Unfinished crawl for these same settings? Then continue it.
    job = hashlib.sha1("|".join([key(start), link_filter, selector]).encode()).hexdigest()[:10]
    state_file = os.path.join(DATA, f"state-{job}.json")
    if os.path.exists(state_file):
        with open(state_file, encoding="utf-8") as f:
            state = json.load(f)
        queue, seen, fails = deque(state["queue"]), set(state["seen"]), state["fails"]
        print(f"Resuming: {len(queue)} pages waiting, {before} links already saved")
    else:
        queue, seen, fails = deque([start]), {key(start)}, {}
        print(f"New pass from {start}, {before} links already saved")

    def added():
        return len(found) - before

    def reached():
        return target is not None and added() >= target

    def stop():
        return reached() or time.time() >= deadline

    pages_done, errors_in_row, last_push = 0, 0, time.time()

    with open_links() as f, sync_playwright() as pw:
        writer = csv.writer(f)
        browser = pw.chromium.launch()
        page = browser.new_page(viewport={"width": 1366, "height": 900})

        def checkpoint():
            nonlocal last_push
            write_state(state_file, queue, seen, fails)
            if os.environ.get("PUSH") and time.time() - last_push >= CHECKPOINT_SECONDS:
                try:
                    push_progress()
                except subprocess.CalledProcessError as e:
                    print(f"Checkpoint push failed, will retry: {e}")
                last_push = time.time()

        def save(url, source, name="", wid="", image=""):
            k = key(url)
            if (not reached() and k not in found
                    and k != key(start) and matches(url, link_filter)):
                found.add(k)
                writer.writerow([len(found), url, name, wid, image, source])
                f.flush()
                print(f"[new {added()}/{target or 'all'}] {url}", flush=True)

        def collect(source):
            """Save and queue what is on screen; return the items currently shown."""
            shown = set()
            if selector:
                for raw, name, wid, image in cards(page, selector):
                    shown.add(raw)
                    url = clean(raw)
                    if url:
                        save(url, source, name, wid, image)
            for raw in hrefs(page):
                if not selector:
                    shown.add(raw)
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
            return shown

        checkpoint()
        while queue and not stop():
            current = queue[0]              # stays queued until fully processed
            print(f"--- page: {current} ({len(queue)} waiting)", flush=True)
            try:
                resp = page.goto(current, wait_until="domcontentloaded", timeout=45000)
                status = resp.status if resp else 200
                if status >= 400 and status not in (403, 408, 429) and status < 500:
                    print(f"HTTP {status}, skipping")
                    queue.popleft()
                    continue
                if status >= 400:
                    raise RuntimeError(f"HTTP {status}")
                page.wait_for_timeout(3000)
                # scroll / "load more" until nothing new shows up
                on_page, stale = set(), 0
                while stale < 4 and not stop():
                    shown = collect(current)
                    checkpoint()
                    stale = stale + 1 if shown <= on_page else 0
                    on_page |= shown
                    if stop():
                        break
                    page.mouse.wheel(0, 5000)
                    more = page.locator("button:has-text('Load more'), button:has-text('Show more')")
                    if more.count() and more.first.is_visible() and more.first.is_enabled():
                        more.first.click(timeout=3000)
                    page.wait_for_timeout(1500)
                errors_in_row = 0
                if stale >= 4:              # page fully read
                    queue.popleft()
                    pages_done += 1
            except Exception as e:
                print(f"Error on {current}: {e}")
                queue.popleft()
                fails[current] = fails.get(current, 0) + 1
                if fails[current] < 3:
                    queue.append(current)   # try again later
                errors_in_row += 1
                if errors_in_row >= 10:
                    print("10 errors in a row, stopping. Progress is kept.")
                    break
            checkpoint()

        browser.close()

    if queue:
        write_state(state_file, queue, seen, fails)
    elif os.path.exists(state_file):
        os.remove(state_file)               # finished: next run re-scans from the start

    print(f"Done: {added()} new links, {len(found)} total, {len(queue)} pages waiting -> {OUT}")

    # Ran out of time with work left: ask the workflow to start the next run.
    more = bool(queue) and time.time() >= deadline and not reached() and (added() or pages_done)
    set_output(more=str(bool(more)).lower(),
               remaining="" if target is None else max(target - added(), 0))
    if not found and not queue:
        sys.exit("No matching links found (check the filter, or the site may block GitHub IPs)")
    if errors_in_row >= 10:
        sys.exit("Stopped because of repeated errors")


if __name__ == "__main__":
    if sys.argv[1:] == ["--push"]:
        os.makedirs(DATA, exist_ok=True)
        push_progress()
    else:
        main()
