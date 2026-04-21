"""
koottam.tinkerhub.org — Event Report Scraper
=============================================
Usage:
  1. pip install playwright openpyxl
  2. playwright install chromium
  3. python scraper.py
     → If no session.json exists, it will ask you to paste your localStorage token
     → Outputs events.xlsx when done
"""

from playwright.sync_api import sync_playwright
import openpyxl
from openpyxl.styles import Font, PatternFill
import re
from pathlib import Path
import json
import os
import time
import random
import unicodedata

# ── CONFIG ────────────────────────────────────────────────────────────────────
BASE_URL    = "https://koottam.tinkerhub.org"
LIST_URL    = "https://koottam.tinkerhub.org/events"
OUTPUT_FILE = "events.xlsx"

# Delays between actions (seconds) — keeps us from getting rate limited
DELAY_BETWEEN_EVENTS   = (2, 4)    # random range between each event page visit
DELAY_BETWEEN_PAGES    = (1, 3)    # random range between pagination clicks
DELAY_AFTER_NAVIGATION = (1, 2)    # random range after any navigation



def safe_filename(name):
    name = unicodedata.normalize("NFKD", name)
    name = name.encode("ascii", "ignore").decode("ascii")
    name = re.sub(r'[^a-zA-Z0-9]+', "_", name)
    return name.strip("_") or "event"

def download_file(context, url, save_path, retries=3):
    for attempt in range(retries):
        try:
            response = context.request.get(url)
            if response.ok:
                with open(save_path, "wb") as f:
                    f.write(response.body())
                return True
            else:
                print(f"      ❌ Status {response.status} (attempt {attempt+1})")
        except Exception as e:
            print(f"      ❌ Error (attempt {attempt+1}): {e}")

        time.sleep(1)

    return False

def sleep(range_tuple):
    """Sleep for a random duration within the given (min, max) range."""
    duration = random.uniform(*range_tuple)
    time.sleep(duration)

def get_extension(url):
    clean = url.split("?")[0]
    if "." in clean:
        return clean.split(".")[-1]
    return "jpg"

# ── STEP 1: BUILD SESSION FROM LOCALSTORAGE ───────────────────────────────────
def build_session():
    print("\n" + "="*60)
    print("SESSION SETUP")
    print("="*60)
    print("1. Open https://koottam.tinkerhub.org in Chrome")
    print("2. Log in if not already")
    print("3. Press F12 → Console tab")
    print("4. Paste this and press Enter:")
    print("       localStorage.getItem('user-storage')")
    print("5. Copy the entire output (including the outer quotes)\n")

    raw = input("Paste the value here then press ENTER:\n> ").strip()

    # Strip surrounding quotes if user copied them
    if raw.startswith('"') and raw.endswith('"'):
        raw = raw[1:-1]
    # Unescape if double-escaped
    if '\\"' in raw and '"state"' not in raw:
        raw = raw.replace('\\"', '"')

    session = {
        "cookies": [],
        "origins": [{
            "origin": BASE_URL,
            "localStorage": [{"name": "user-storage", "value": raw}]
        }]
    }

    with open("session.json", "w") as f:
        json.dump(session, f, indent=2)

    print("\n✅ session.json created successfully!\n")


# ── STEP 2: COLLECT ALL EVENT URLS ───────────────────────────────────────────
def get_event_urls(page):
    print("\n" + "="*60)
    print("COLLECTING EVENT URLs")
    print("="*60)

    all_urls = []

    page.goto(LIST_URL)
    page.wait_for_load_state("networkidle")
    sleep(DELAY_AFTER_NAVIGATION)

    # Click Past tab
    page.locator("div.px-3.py-2", has_text="Past").click()
    page.wait_for_load_state("networkidle")
    sleep(DELAY_AFTER_NAVIGATION)

    page_num = 1

    while True:
        print(f"\n  Page {page_num}:")

        # Get all rows
        rows = page.locator("tbody tr").all()
        print(f"  → {len(rows)} rows found")

        # Collect event names + row index on this page
        # We'll click each row directly (not the button) since the whole row is clickable
        row_count = len(rows)

        for i in range(row_count):
            # Re-fetch rows each iteration (DOM may update)
            rows = page.locator("tbody tr").all()
            if i >= len(rows):
                break

            row = rows[i]

            # Get event name for logging
            name_el = row.locator("span.font-medium")
            name = name_el.first.inner_text().strip() if name_el.count() > 0 else f"Row {i+1}"

            # Check if it has a "View" button or a "Complete" button
            view_btn   = row.locator("button", has_text="View")
            complete_btn = row.locator("button", has_text="Complete")

            if view_btn.count() == 0 and complete_btn.count() == 0:
                print(f"    - Skipping '{name}' (no button found)")
                continue

            if complete_btn.count() > 0:
                print(f"    - Skipping '{name}' (report not submitted yet)")
                continue

            try:
                # Click the whole row — it's cursor-pointer so it navigates
                row.click()
                page.wait_for_load_state("networkidle")
                sleep((0.8, 1.5))

                url = page.url
                if url and url != LIST_URL and url not in all_urls:
                    all_urls.append(url)
                    print(f"    + '{name}' → {url}")
                else:
                    print(f"    ? '{name}' — URL didn't change: {url}")

            except Exception as e:
                print(f"    ⚠️  '{name}' failed: {e}")

            # Go back to the list
            page.go_back()
            page.wait_for_load_state("networkidle")
            sleep(DELAY_AFTER_NAVIGATION)

            # Re-click Past tab (resets to Active on back)
            page.locator("div.px-3.py-2", has_text="Past").click()
            page.wait_for_load_state("networkidle")
            sleep((0.5, 1))

            # Re-navigate to the correct page number
            for _ in range(page_num - 1):
                page.locator("button", has_text="Next").click()
                page.wait_for_load_state("networkidle")
                sleep((0.5, 1))

        # Next page
        next_btn = page.locator("button", has_text="Next")
        if next_btn.count() > 0 and next_btn.is_enabled():
            next_btn.click()
            page.wait_for_load_state("networkidle")
            sleep(DELAY_BETWEEN_PAGES)
            page_num += 1
        else:
            print(f"\n  No more pages.")
            break

    print(f"\n✅ Collected {len(all_urls)} event URLs total")
    return all_urls

def extract_section(page, title):
    """
    Given a section heading like 'Attendees', 'Hosts', 'Organizers', 'Missed',
    returns (count_string, [list_of_names]).
    """
    # Look through all flex-col containers for one whose heading matches
    containers = page.locator(
        "div.flex.flex-col.gap-4, div.flex.flex-col.gap-y-4"
    ).all()

    for container in containers:
        heading = container.locator("span.font-semibold.text-lg")
        if heading.count() == 0:
            continue
        if heading.first.inner_text().strip() != title:
            continue

        # Badge count
        badge = container.locator("span.styles__ModernBadgeStyles\\.label")
        count = badge.first.inner_text().strip() if badge.count() > 0 else "0"

        # Names from avatar labels
        # Try multiple ways to get full names
        names = []

        # 1. Visible labels
        name_els = container.locator("span.text-\\[10px\\]").all()
        names.extend([n.inner_text().strip() for n in name_els if n.inner_text().strip()])

        # 2. Try img alt (sometimes contains full name)
        img_els = container.locator("img").all()
        for img in img_els:
            alt = img.get_attribute("alt")
            if alt and alt.strip() and alt not in names:
                names.append(alt.strip())

        # Remove duplicates
        names = list(dict.fromkeys(names))

        return count, names

    return "0", []


# ── STEP 4: SCRAPE A SINGLE EVENT PAGE ───────────────────────────────────────
def scrape_event(page, url):
    page.goto(url)
    page.wait_for_load_state("networkidle")
    sleep(DELAY_AFTER_NAVIGATION)

    def text(sel, default=""):
        el = page.query_selector(sel)
        return el.inner_text().strip() if el else default

    def texts(sel):
        return [e.inner_text().strip() for e in page.query_selector_all(sel)]

    # ── Basic info ──────────────────────────────────────────────────────────
    name        = text("h3.text-2xl")
    description = text("p.text-sm.text-\\[\\#667085\\]")

    date_spans  = texts("span.text-sm.font-semibold.text-\\[\\#6941C6\\]")
    date_start  = date_spans[0] if len(date_spans) > 0 else ""
    date_end    = date_spans[1] if len(date_spans) > 1 else ""

    # ── Banner / Poster ─────────────────────────────────────────────
    banner_url = ""
    banner_el = page.locator("img[alt='event']")
    if banner_el.count() > 0:
        banner_url = banner_el.first.get_attribute("src") or ""

    # Location: under the h5 "Location" heading
    location = ""
    loc_heading = page.locator("h5.font-semibold.text-lg", has_text="Location")
    if loc_heading.count() > 0:
        loc_parent = loc_heading.first.locator("..")
        loc_span = loc_parent.locator("span.text-sm")
        if loc_span.count() > 0:
            location = loc_span.first.inner_text().strip()

    # ── People sections ─────────────────────────────────────────────────────
    hosts_count,      hosts      = extract_section(page, "Hosts")
    organizers_count, organizers = extract_section(page, "Organizers")
    attendees_count,  attendees  = extract_section(page, "Attendees")
    missed_count,     missed     = extract_section(page, "Missed")

    # Format people lists — fall back to just the count if names aren't shown
    def fmt_people(names, count):
        if names:
            return ", ".join(names)
        if count and count != "0":
            return f"(count: {count})"
        return "0"

    # ── Report meta ─────────────────────────────────────────────────────────
    reported_by  = ""
    makers_rated = ""
    meta_spans   = page.query_selector_all("span.text-\\[\\#575757\\].text-xs")
    if len(meta_spans) > 0:
        reported_by  = meta_spans[0].inner_text().strip()
    if len(meta_spans) > 1:
        makers_rated = meta_spans[1].inner_text().strip()

    # ── Ratings ─────────────────────────────────────────────────────────────
    ratings = {}
    rating_rows = page.locator("div.flex.items-center.gap-3.mr-4").all()
    for rating_row in rating_rows:
        label_el = rating_row.locator("span.whitespace-nowrap")
        if label_el.count() == 0:
            continue
        label = label_el.first.inner_text().strip()
        all_spans = rating_row.locator("span").all()
        pcts = [s.inner_text().strip() for s in all_spans if "%" in s.inner_text()]
        if pcts:
            ratings[label] = f"{pcts[0]} / {pcts[-1]}" if len(pcts) >= 2 else pcts[0]

    # ── Photos ──────────────────────────────────────────────────────────────
    photos = []
    photo_urls = []

    photo_rows = page.locator("div.flex.gap-6.items-center").all()
    for photo_row in photo_rows:
        a_tag = photo_row.locator("a[href*='appbucket-hoomans']")
        label = photo_row.locator("span.text-sm.font-medium")

        if a_tag.count() > 0:
            href = a_tag.first.get_attribute("href") or ""
            label_text = label.first.inner_text().strip() if label.count() > 0 else "Photo"

            photos.append(f"{label_text}: {href}")
            photo_urls.append(href)

    return {
        "Event Name":          name,
        "Description":         description,
        "Start":               date_start,
        "End":                 date_end,
        "Location":            location,
        "Reported By":         reported_by,
        "Banner URL": banner_url,
        "Makers Rated":        makers_rated,
        "Hosts (#)":           hosts_count,
        "Hosts":               fmt_people(hosts, hosts_count),
        "Organizers (#)":      organizers_count,
        "Organizers":          fmt_people(organizers, organizers_count),
        "Attendees (#)":       attendees_count,
        "Attendees":           fmt_people(attendees, attendees_count),
        "Missed (#)":          missed_count,
        "Missed":              fmt_people(missed, missed_count),
        "Overall Rating":      ratings.get("Overall", ""),
        "Learning Rating":     ratings.get("Learning", ""),
        "Networking Rating":   ratings.get("Networking / Community", ""),
        "Organization Rating": ratings.get("Organization / Host", ""),
        "Photo URLs": photo_urls,
        "URL":                 url,
    }


# ── STEP 5: EXPORT TO EXCEL ───────────────────────────────────────────────────
def export_excel(data, filename=OUTPUT_FILE):
    if not data:
        print("⚠️  No data to export.")
        return

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Events"

    headers = list(data[0].keys())
    ws.append(headers)

    # Style header row
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="6941C6")

    for row in data:
        formatted_row = []
        for h in headers:
            val = row.get(h, "")
            if isinstance(val, list):
                val = ", ".join(val)
            formatted_row.append(val)

        ws.append(formatted_row)

    # Auto-width columns
    for col in ws.columns:
        max_len = max((len(str(c.value or "")) for c in col), default=10)
        ws.column_dimensions[col[0].column_letter].width = min(max_len + 4, 80)

    # Freeze header row
    ws.freeze_panes = "A2"

    wb.save(filename)
    print(f"\n✅ Saved {len(data)} events → {filename}")


# ── MAIN ──────────────────────────────────────────────────────────────────────
if __name__ == "__main__":

    if not os.path.exists("session.json"):
        build_session()

    with sync_playwright() as p:
        browser = p.chromium.launch(
            headless=False,   # keep visible so you can see what's happening
            slow_mo=300,      # 300ms between every action — gentle on the server
        )
        context = browser.new_context(
            storage_state="session.json",
            viewport={"width": 1280, "height": 800},
        )
        page = context.new_page()

        # ── Verify login worked ──────────────────────────────────────────────
        print("\nOpening site...")
        page.goto(BASE_URL)
        page.wait_for_load_state("networkidle")
        sleep((1, 2))

        if "login" in page.url.lower() or "signin" in page.url.lower():
            print("\n❌ Session expired or invalid.")
            print("   Delete session.json and run the script again to re-enter your token.")
            browser.close()
            exit(1)

        print("✅ Logged in successfully!")

        # ── Collect all event URLs first ─────────────────────────────────────
        URLS_FILE = "event_urls.txt"

        # ── Load or collect event URLs ─────────────────────────────────────
        if os.path.exists(URLS_FILE):
            print("\n📂 Found existing event_urls.txt — loading URLs...")
            with open(URLS_FILE, "r") as f:
                urls = [line.strip() for line in f if line.strip()]

            print(f"✅ Loaded {len(urls)} URLs from file")

        else:
            print("\n🌐 No saved URLs found — scraping fresh...")
            urls = get_event_urls(page)

            if not urls:
                print("\n❌ No event URLs found.")
                browser.close()
                exit(1)

            with open(URLS_FILE, "w") as f:
                f.write("\n".join(urls))

            print(f"💾 Saved {len(urls)} URLs → {URLS_FILE}")
        # ── Scrape each event ────────────────────────────────────────────────
        print("\n" + "="*60)
        print("SCRAPING EVENT PAGES")
        print("="*60)

        all_data = []
        failed   = []


        photos_dir = Path("photos")
        photos_dir.mkdir(exist_ok=True)

        for i, url in enumerate(urls):
            print(f"\n  [{i+1}/{len(urls)}] {url}")
            try:
                data = scrape_event(page, url)

                # ── CREATE EVENT FOLDER ──
                event_name_safe = safe_filename(data["Event Name"] or f"event_{i+1}")
                event_dir = photos_dir / event_name_safe
                event_dir.mkdir(exist_ok=True)

                local_photos = []

                # ── DOWNLOAD BANNER ──
                if data.get("Banner URL"):
                    ext = get_extension(data["Banner URL"])
                    banner_path = event_dir / f"banner.{ext}"
                    print(f"    ↓ Downloading banner...")
                    if download_file(context, data["Banner URL"], banner_path):
                        data["Banner Local"] = str(banner_path)

                # ── DOWNLOAD PHOTOS ──
                for idx, purl in enumerate(data.get("Photo URLs", []), start=1):
                    ext = get_extension(purl)
                    file_path = event_dir / f"photo_{idx}.{ext}"

                    print(f"    ↓ Photo {idx}")
                    if download_file(context, purl, file_path):
                        local_photos.append(str(file_path))

                # Save local paths
                data["Local Photos"] = local_photos

                all_data.append(data)

                print(f"  ✓ '{data['Event Name']}' — {data['Attendees (#)']} attendees")

                # ── CREATE EVENT FOLDER ──
                event_name_safe = safe_filename(data["Event Name"] or f"event_{i+1}")
                event_dir = photos_dir / event_name_safe
                event_dir.mkdir(exist_ok=True)

                # ── DOWNLOAD BANNER ──
                if data.get("Banner URL"):
                    ext = get_extension(data["Banner URL"])
                    banner_path = event_dir / f"banner.{ext}"
                    print(f"    ↓ Downloading banner...")
                    download_file(context, data["Banner URL"], banner_path)

                # ── DOWNLOAD PHOTOS ──
                for idx, url in enumerate(data.get("Photo URLs", []), start=1):
                    ext = get_extension(url)
                    file_path = event_dir / f"photo_{idx}.{ext}"

                    print(f"    ↓ Photo {idx}")
                    download_file(context, url, file_path)

            except Exception as e:
                print(f"  ⚠️  Failed: {e}")
                failed.append(url)

            sleep(DELAY_BETWEEN_EVENTS)

        browser.close()

    # ── Export ───────────────────────────────────────────────────────────────
    print("\n" + "="*60)
    print("EXPORTING")
    print("="*60)
    export_excel(all_data)

    photos_dir = Path("photos")
    photos_dir.mkdir(exist_ok=True)


    if failed:
        print(f"\n⚠️  {len(failed)} events failed to scrape:")
        for u in failed:
            print(f"   {u}")
        print("   You can manually visit these URLs to check what went wrong.")

    print("\nDone! 🎉")
