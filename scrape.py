import asyncio, csv, json, os, re, subprocess
from datetime import datetime, timezone
from pathlib import Path
from urllib.parse import urlparse

from openpyxl import Workbook
from playwright.async_api import async_playwright

REMOTE = os.getenv("REMOTE", "mega:foodiesposts")
WORKERS = int(os.getenv("WORKERS") or 4)
BATCH = 20
OUT = Path("output")
FIELDS = ["link", "status", "full_name", "username", "bio", "description",
          "profile_url", "cover_url", "avatar_file", "cover_file",
          "error", "scraped_at"]


def read_links():
    links = []
    with open("links.csv", newline="", encoding="utf-8-sig") as f:
        for row in csv.reader(f):
            for cell in row:
                cell = cell.strip()
                if cell.startswith("http"):
                    links.append(cell)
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
    return subprocess.run(["rclone", *args], check=True,
                          capture_output=True, text=True).stdout


def load_previous():
    rclone("mkdir", REMOTE)
    if "scraped_data.csv" not in rclone("lsf", REMOTE, "--files-only").splitlines():
        return {}
    rclone("copyto", f"{REMOTE}/scraped_data.csv", str(OUT / "scraped_data.csv"))
    with open(OUT / "scraped_data.csv", newline="", encoding="utf-8-sig") as f:
        return {r["link"]: r for r in csv.DictReader(f)}


def save(rows):
    with open(OUT / "scraped_data.csv", "w", newline="", encoding="utf-8-sig") as f:
        w = csv.DictWriter(f, fieldnames=FIELDS, extrasaction="ignore")
        w.writeheader()
        w.writerows(rows.values())
    wb = Workbook()
    ws = wb.active
    ws.title = "Creators"
    ws.append(FIELDS)
    for r in rows.values():
        ws.append([r.get(k, "") for k in FIELDS])
        for cell in ws[ws.max_row]:
            cell.data_type = "s"  # never treat scraped text as a formula
    wb.save(OUT / "scraped_data.xlsx")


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


async def scrape(context, link, sem):
    async with sem:
        slug = re.sub(r"[^\w.-]", "_", urlparse(link).path.rstrip("/").split("/")[-1])
        row = {"link": link, "status": "failed", "username": slug,
               "scraped_at": datetime.now(timezone.utc).isoformat(timespec="seconds")}
        page = await context.new_page()
        try:
            await page.goto(link, wait_until="domcontentloaded", timeout=60000)
            await page.wait_for_selector(".g-user-name", timeout=45000)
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
                    suffix = folder[:-1]
                    row[column] = await download(context, url, folder, f"{safe}_{suffix}", link)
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


async def main():
    for d in ("avatars", "covers", "debug"):
        (OUT / d).mkdir(parents=True, exist_ok=True)
    rows = load_previous()
    todo = [l for l in read_links() if rows.get(l, {}).get("status") != "done"]
    print(f"{len(todo)} profiles to scrape, {WORKERS} in parallel")

    async with async_playwright() as p:
        browser = await p.chromium.launch()
        context = await browser.new_context(viewport={"width": 1280, "height": 900}, locale="en-US")
        sem = asyncio.Semaphore(WORKERS)
        for i in range(0, len(todo), BATCH):
            for row in await asyncio.gather(*(scrape(context, l, sem) for l in todo[i:i + BATCH])):
                rows[row["link"]] = row
            # images first, so the sheet never lists a file that is not on Mega
            for folder in ("avatars", "covers"):
                rclone("copy", str(OUT / folder), f"{REMOTE}/{folder}")
            save(rows)
            for name in ("scraped_data.csv", "scraped_data.xlsx"):
                rclone("copyto", str(OUT / name), f"{REMOTE}/{name}")
        await browser.close()


if __name__ == "__main__":
    asyncio.run(main())
