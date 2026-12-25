import asyncio, csv, json, os, re, subprocess, time
from datetime import datetime, timezone
from pathlib import Path
from urllib.parse import urlparse

from openpyxl import Workbook
from playwright.async_api import async_playwright

FOLDER = os.getenv("MEGA_FOLDER", "foodiesposts")
FULL_PERCENT = float(os.getenv("FULL_PERCENT") or 90)  # switch account at this % used
WORKERS = int(os.getenv("WORKERS") or 4)
BATCH = 20
RUN_MINUTES = 300  # stop cleanly before GitHub's time limit, then continue
MAX_FAILS = 3      # give up on a link after failing in this many runs
WAIT_MS = 15000    # wait per try, and pause before the next try
TRIES = 5          # tries per page
OUT = Path("output")
FILE_COLUMNS = ("avatar_file", "cover_file")
FIELDS = ["link", "status", "mega_account", "full_name", "username", "bio",
          "description", "profile_url", "cover_url", "avatar_file",
          "cover_file", "error", "scraped_at"]


def clean_link(link):
    """Same profile = same key (ignores ?query, #part and trailing /)."""
    u = urlparse(link.strip())
    return f"{u.scheme}://{u.netloc.lower()}{u.path.rstrip('/')}"


def read_links():
    """Read only the 'link' (or 'links') column of links.csv."""
    with open("links.csv", newline="", encoding="utf-8-sig") as f:
        reader = csv.DictReader(f)
        names = reader.fieldnames or []
        column = next((n for n in names if n.strip().lower() in ("link", "links")), None)
        if column is None:
            raise SystemExit(f"links.csv has no 'link' column. Its first line is: {names}")
        links = [clean_link(r[column]) for r in reader
                 if (r[column] or "").strip().startswith("http")]
    return list(dict.fromkeys(links))


def plain(text):
    """Remove HTML tags and links, keep just the text."""
    text = re.sub(r"<br\s*/?>", "\n", text or "", flags=re.I)
    text = re.sub(r"<[^>]+>", "", text)
    text = re.sub(r"(https?://|www\.)\S+", "", text)
    text = re.sub(r"\b[\w-]+(\.[\w-]+)*\.(com|net|org|me|co|io|ee|link|bio)\b(/\S*)?", "", text)
    text = re.sub(r"[ \t]+", " ", text)
    return re.sub(r"\n\s*\n+", "\n", text).strip()


def rclone(*args):
    res = subprocess.run(["rclone", *args], capture_output=True, text=True)
    if res.returncode:
        print(f"rclone {args[0]} failed:\n{res.stderr.strip()}", flush=True)
        res.check_returncode()
    return res.stdout


# ---------- Mega accounts ----------

def find_accounts():
    """Every 'type = mega' remote in the rclone config, as {name: email}."""
    conf = json.loads(rclone("config", "dump"))
    names = [n for n, c in conf.items() if c.get("type") == "mega"]
    names.sort(key=lambda n: [int(t) if t.isdigit() else t for t in re.split(r"(\d+)", n)])
    if not names:
        raise SystemExit("No Mega remotes found. Check the RCLONE_CONF secret.")
    return {n: conf[n].get("user", n) for n in names}


class Mega:
    def __init__(self):
        self.accounts = find_accounts()
        self.used = {}      # remote -> bytes used
        self.limit = {}     # remote -> bytes allowed
        self.broken = set()
        self.cleaned = set()  # bins already emptied in this run
        self.sheet = None     # account that took the sheet last
        self.fails = {}      # link -> number of failed tries
        self.skipped = set()  # links with nothing to add to the sheet

    def empty_bin(self, name):
        """Permanently delete the account's rubbish bin, once per run.
        Returns True if it was emptied just now."""
        if name in self.cleaned:
            return False
        self.cleaned.add(name)
        print(f"Emptying the rubbish bin on {name}", flush=True)
        try:
            rclone("cleanup", f"{name}:")
        except subprocess.CalledProcessError:
            return False
        self.used.pop(name, None)   # read the usage again
        return True

    def pick(self, size, preferred_email=""):
        """First account with room. Tries the row's previous account first."""
        names = sorted(self.accounts, key=lambda n: self.accounts[n] != preferred_email)
        for name in names:
            if name in self.broken:
                continue
            try:
                self.read_usage(name)
                if self.used[name] + size > self.limit[name] and self.empty_bin(name):
                    self.read_usage(name)
            except Exception:
                print(f"Skipping {name}: cannot read it", flush=True)
                self.broken.add(name)
                continue
            if self.used[name] + size <= self.limit[name]:
                self.used[name] += size
                return name
        return None

    def read_usage(self, name):
        if name in self.used:
            return
        about = json.loads(rclone("about", f"{name}:", "--json"))
        total = about.get("total") or 20 * 1024**3
        self.used[name] = about["used"]
        self.limit[name] = total * FULL_PERCENT / 100
        print(f"{name}: {about['used'] / total:.0%} used", flush=True)

    def upload(self, rows):
        """Upload each row's images and write the account email on the row.
        If one account fails, its rows move on to the next account."""
        pending = [(r, [r[c] for c in FILE_COLUMNS if r.get(c)]) for r in rows]
        pending = [(r, files) for r, files in pending if files]
        while pending:
            groups = {}
            for row, files in pending:
                size = sum((OUT / f).stat().st_size for f in files)
                name = self.pick(size, row.get("old_account", ""))
                if name is None:
                    not_uploaded(row, "no Mega account with free space")
                    continue
                groups.setdefault(name, []).append((row, files))

            pending = []
            for name, items in groups.items():
                listing = OUT / "upload_list.txt"
                listing.write_text("".join(f"{f}\n" for _, files in items for f in files), encoding="utf-8")
                try:
                    rclone("copy", str(OUT), f"{name}:{FOLDER}", "--files-from", str(listing),
                           "--mega-hard-delete")
                except subprocess.CalledProcessError:
                    if self.empty_bin(name):
                        print(f"{name} failed, trying it again", flush=True)
                    else:
                        print(f"{name} failed, trying the next account", flush=True)
                        self.broken.add(name)
                    pending += items
                    continue
                for row, files in items:
                    row["mega_account"] = self.accounts[name]
                    for f in files:
                        (OUT / f).unlink(missing_ok=True)
                print(f"Uploaded {len(items)} profiles to {name} ({self.accounts[name]})", flush=True)


def not_uploaded(row, reason):
    for c in FILE_COLUMNS:
        row[c] = ""
    row["status"] = "failed"      # retried on the next run
    row["error"] = reason


# ---------- Sheet ----------

def fetch(mega, filename):
    """Download every copy of a file, from whichever accounts have it."""
    copies = []
    for name in mega.accounts:
        # a failed login stops the run, so an existing sheet is never missed
        found = rclone("lsf", f"{name}:", "-R", "--files-only",
                       "--include", f"/{FOLDER}/{filename}")
        if found.strip():
            local = OUT / f"{name}_{filename}"
            rclone("copyto", f"{name}:{FOLDER}/{filename}", str(local))
            print(f"Found {filename} on {name}", flush=True)
            copies.append(local)
    return copies


def rank(r):
    return (r.get("status") == "done" and bool(r.get("mega_account")), r.get("scraped_at") or "")


def load_previous(mega):
    """Combine all old sheets, so nothing is lost when the sheet moves."""
    rows = {}
    for path in fetch(mega, "scraped_data.csv"):
        with open(path, newline="", encoding="utf-8-sig") as f:
            for r in csv.DictReader(f):
                link = clean_link(r["link"])
                if link not in rows or rank(r) > rank(rows[link]):
                    rows[link] = r
    return rows


def load_skipped(mega):
    """Links that are not found or have no images, kept outside the sheet."""
    for path in fetch(mega, "skipped_links.txt"):
        mega.skipped.update(path.read_text(encoding="utf-8").split())


def load_fails(mega):
    if os.getenv("RETRY_FAILED") == "true":
        return
    for path in fetch(mega, "failed_links.json"):
        for link, n in json.loads(path.read_text(encoding="utf-8")).items():
            mega.fails[link] = max(n, mega.fails.get(link, 0))


def report(more):
    """Tells the workflow whether to start another run."""
    if os.getenv("GITHUB_OUTPUT"):
        with open(os.environ["GITHUB_OUTPUT"], "a") as f:
            f.write(f"more={'true' if more else 'false'}\n")


def backfill(rows, mega):
    """Fill mega_account on old rows by checking where their files really are."""
    missing = [r for r in rows.values()
               if not r.get("mega_account") and any(r.get(c) for c in FILE_COLUMNS)]
    for name, email in mega.accounts.items():
        if not missing:
            return
        try:
            found = set(rclone("lsf", f"{name}:{FOLDER}", "-R", "--files-only").splitlines())
        except subprocess.CalledProcessError:
            continue
        for row in missing:
            if any(row.get(c) in found for c in FILE_COLUMNS):
                row["mega_account"] = email
        missing = [r for r in missing if not r.get("mega_account")]


def save(rows, mega):
    """The sheet gets only rows that are done AND uploaded to Mega."""
    for link, r in rows.items():
        no_images = not any(r.get(c) for c in FILE_COLUMNS)
        if r.get("status") == "not_found" or (r.get("status") == "done" and no_images):
            mega.skipped.add(link)
    clean = [r for r in rows.values()
             if r.get("status") == "done" and r.get("mega_account")]
    (OUT / "skipped_links.txt").write_text("\n".join(sorted(mega.skipped)) + "\n", encoding="utf-8")
    (OUT / "failed_links.json").write_text(json.dumps(mega.fails), encoding="utf-8")
    with open(OUT / "scraped_data.csv", "w", newline="", encoding="utf-8-sig") as f:
        w = csv.DictWriter(f, fieldnames=FIELDS, extrasaction="ignore")
        w.writeheader()
        w.writerows(clean)
    wb = Workbook()
    ws = wb.active
    ws.title = "Creators"
    ws.append(FIELDS)
    for r in clean:
        ws.append([r.get(k, "") for k in FIELDS])
        for cell in ws[ws.max_row]:
            cell.data_type = "s"  # never treat scraped text as a formula
    wb.save(OUT / "scraped_data.xlsx")
    save_to_mega(mega)


def save_to_mega(mega):
    """Put the sheet on ONE account: the first one that accepts it."""
    for name in sorted(mega.accounts, key=lambda n: n != mega.sheet) if mega.sheet else mega.accounts:
        for retry in (False, True):
            try:
                for filename in ("skipped_links.txt", "failed_links.json",
                                 "scraped_data.csv", "scraped_data.xlsx"):
                    # hard delete: replaced copies never go to the rubbish bin
                    rclone("copyto", str(OUT / filename), f"{name}:{FOLDER}/{filename}",
                           "--mega-hard-delete")
            except subprocess.CalledProcessError:
                if not retry and mega.empty_bin(name):
                    continue
                print(f"Cannot save the sheet on {name}, trying the next account", flush=True)
                break
            mega.sheet = name
            print(f"Sheet saved on {name} ({mega.accounts[name]})", flush=True)
            return
    raise SystemExit("No account accepted the sheet. Download it from the run's 'sheet' artifact.")


# ---------- Scraping ----------

async def json_ld(page):
    for raw in await page.locator('script[type="application/ld+json"]').all_text_contents():
        try:
            data = json.loads(raw)
        except json.JSONDecodeError:
            continue
        if isinstance(data, dict) and data.get("@type") == "ProfilePage":
            return data.get("mainEntity", {})
    return {}


async def first_text(page, selector):
    loc = page.locator(selector).first
    return (await loc.inner_text()).strip() if await loc.count() else ""


async def download(context, url, folder, name, referer):
    res = await context.request.get(url, headers={"Referer": referer}, timeout=60000)
    ctype = res.headers.get("content-type", "")
    if not res.ok or not ctype.startswith("image/"):
        raise RuntimeError(f"image download failed: HTTP {res.status} {ctype}")
    ext = {"image/png": ".png", "image/webp": ".webp"}.get(ctype.split(";")[0], ".jpg")
    path = OUT / folder / f"{name}{ext}"
    path.write_bytes(await res.body())
    return f"{folder}/{path.name}"


async def open_profile(page, link):
    """Open the page. Returns False at once for the 'page is not available' screen.
    Slow pages get TRIES tries of WAIT_MS each, with a WAIT_MS pause between them."""
    for attempt in range(1, TRIES + 1):
        try:
            await page.goto(link, wait_until="domcontentloaded", timeout=WAIT_MS)
            # whichever appears first: the profile or the 404 box
            await page.wait_for_selector(".g-user-name, .b-wrapper-404", timeout=WAIT_MS)
            return not await page.locator(".b-wrapper-404").count()
        except Exception as e:
            if attempt == TRIES:
                raise
            print(f"retry {attempt}: {link} ({str(e).splitlines()[0][:80]})", flush=True)
            await page.wait_for_timeout(WAIT_MS)


async def scrape(context, link, sem):
    async with sem:
        slug = re.sub(r"[^\w.-]", "_", urlparse(link).path.rstrip("/").split("/")[-1])
        row = {"link": link, "status": "failed", "username": slug,
               "scraped_at": datetime.now(timezone.utc).isoformat(timespec="seconds")}
        page = await context.new_page()
        try:
            if not await open_profile(page, link):
                row.update(status="not_found", error="page not available")
                print("not_found", link, flush=True)
                return row
            more = page.locator("button.link-trunc").first
            if await more.count():
                await more.click(timeout=5000)
                await page.wait_for_timeout(700)

            person = await json_ld(page)
            cover_img = page.locator("img.b-profile__header__cover-img").first
            cover = await cover_img.get_attribute("src") if await cover_img.count() else ""
            username = (await first_text(page, ".b-profile__names .g-user-username")).lstrip("@")
            username = username or person.get("alternateName") or slug
            safe = re.sub(r"[^\w.-]", "_", username)
            description = plain(person.get("description"))
            row.update(
                full_name=await first_text(page, ".b-profile__names .g-user-name") or person.get("name", ""),
                username=username,
                description=description,
                bio=description or plain(await first_text(page, ".b-user-info__text")),
                profile_url=person.get("image", ""),
                cover_url=cover,
            )

            errors = []
            for url, folder, column in ((row["profile_url"], "avatars", "avatar_file"),
                                        (cover, "covers", "cover_file")):
                if not url:
                    continue
                try:
                    row[column] = await download(context, url, folder, f"{safe}_{folder[:-1]}", link)
                except Exception as e:
                    errors.append(str(e)[:150])
            row["status"] = "partial" if errors else "done"
            row["error"] = "; ".join(errors)
        except Exception as e:
            row["error"] = str(e).splitlines()[0][:200]
            try:
                await page.screenshot(path=OUT / "debug" / f"{slug}.png")
            except Exception:
                pass
        finally:
            await page.close()
        print(row["status"], link, row.get("error", ""), flush=True)
        return row


def merge(old, new):
    """A retry never wipes what an earlier run already saved."""
    merged = {**old, **{k: v for k, v in new.items() if v}}
    merged["error"] = new.get("error", "")
    if old.get("mega_account") and merged.get("mega_account") != old["mega_account"]:
        for c in FILE_COLUMNS:
            merged[c] = new.get(c, "")
    return merged


async def main():
    for d in ("avatars", "covers", "debug"):
        (OUT / d).mkdir(parents=True, exist_ok=True)
    mega = Mega()
    print(f"{len(mega.accounts)} Mega accounts: {', '.join(mega.accounts)}", flush=True)
    rows = load_previous(mega)
    # remove the failed image-URL rows that earlier runs added
    rows = {l: r for l, r in rows.items()
            if not (r.get("status") == "failed"
                    and re.search(r"\.(jpe?g|png|webp|gif)$", l, re.I))}
    backfill(rows, mega)
    load_skipped(mega)
    load_fails(mega)
    todo = [l for l in read_links()
            if rows.get(l, {}).get("status") != "done" and l not in mega.skipped
            and mega.fails.get(l, 0) < MAX_FAILS]
    todo.sort(key=lambda l: mega.fails.get(l, 0))   # new links first, retries last
    print(f"{len(rows)} already in sheet, {len(todo)} to scrape, {WORKERS} in parallel", flush=True)
    if not todo:
        if rows:
            save(rows, mega)
        report(False)
        return

    started, attempted, succeeded = time.monotonic(), 0, 0
    async with async_playwright() as p:
        browser = await p.chromium.launch()
        context = await browser.new_context(viewport={"width": 1280, "height": 900}, locale="en-US")
        sem = asyncio.Semaphore(WORKERS)
        for i in range(0, len(todo), BATCH):
            batch = await asyncio.gather(*(scrape(context, l, sem) for l in todo[i:i + BATCH]))
            for row in batch:
                row["old_account"] = rows.get(row["link"], {}).get("mega_account", "")
            # images first, so the sheet never lists a file that is not on Mega
            mega.upload([r for r in batch if r["status"] == "done"])
            for row in batch:
                row.pop("old_account", None)
                if row["status"] in ("done", "not_found"):
                    succeeded += 1
                    mega.fails.pop(row["link"], None)
                elif "Mega" not in row.get("error", ""):   # a full account is not the link's fault
                    mega.fails[row["link"]] = mega.fails.get(row["link"], 0) + 1
                rows[row["link"]] = merge(rows.get(row["link"], {}), row)
            attempted += len(batch)
            save(rows, mega)
            if mega.pick(1) is None:
                raise SystemExit("All Mega accounts are full or unavailable. Add another account.")
            if time.monotonic() - started > RUN_MINUTES * 60:
                print("Time limit for this run reached", flush=True)
                break
        await browser.close()

    left = len(todo) - attempted
    left += sum(0 < mega.fails.get(l, 0) < MAX_FAILS for l in todo[:attempted])
    print(f"{succeeded} finished in this run, {left} left", flush=True)
    if left and not succeeded:
        print("Nothing succeeded, so not restarting. The site may be down or blocking.", flush=True)
    report(left > 0 and succeeded > 0)


if __name__ == "__main__":
    asyncio.run(main())
