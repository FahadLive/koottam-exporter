"""
koottam.tinkerhub.org - Event Report Scraper

Usage:
  python main.py
  python main.py --section-id 2919
"""

from __future__ import annotations

import argparse
import html
import json
import os
import random
import re
import time
import unicodedata
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.styles import Font, PatternFill
from playwright.sync_api import BrowserContext, Page, sync_playwright

BASE_URL = "https://koottam.tinkerhub.org"
LIST_URL = "https://koottam.tinkerhub.org/events"

DELAY_BETWEEN_EVENTS = (2, 4)
DELAY_BETWEEN_PAGES = (1, 3)
DELAY_AFTER_NAVIGATION = (1, 2)


def safe_filename(name: str) -> str:
    name = unicodedata.normalize("NFKD", name)
    name = name.encode("ascii", "ignore").decode("ascii")
    name = re.sub(r"[^a-zA-Z0-9]+", "_", name)
    return name.strip("_") or "event"


def get_extension(url: str) -> str:
    clean = url.split("?")[0]
    if "." in clean:
        return clean.split(".")[-1]
    return "jpg"


def sleep_random(duration_range: tuple[float, float]) -> None:
    time.sleep(random.uniform(*duration_range))


def parse_count(value: Any) -> int:
    if value is None:
        return 0
    try:
        return int(str(value).strip())
    except ValueError:
        digits = re.findall(r"\d+", str(value))
        return int(digits[0]) if digits else 0


def to_web_path(path_value: str | None) -> str:
    if not path_value:
        return ""
    return path_value.replace("\\", "/")


def download_file(context: BrowserContext, url: str, save_path: Path, retries: int = 3) -> bool:
    for attempt in range(retries):
        try:
            response = context.request.get(url)
            if response.ok:
                with open(save_path, "wb") as f:
                    f.write(response.body())
                return True
            print(f"      [x] Status {response.status} (attempt {attempt + 1})")
        except Exception as exc:
            print(f"      [x] Error (attempt {attempt + 1}): {exc}")
        time.sleep(1)
    return False


def build_session() -> None:
    print("\n" + "=" * 60)
    print("SESSION SETUP")
    print("=" * 60)
    print("1. Open https://koottam.tinkerhub.org in Chrome")
    print("2. Log in if not already")
    print("3. Press F12 -> Console tab")
    print("4. Paste this and press Enter:")
    print("       localStorage.getItem('user-storage')")
    print("5. Copy the full output\n")

    raw = input("Paste the value here then press ENTER:\n> ").strip()

    if raw.startswith('"') and raw.endswith('"'):
        raw = raw[1:-1]
    if '\\"' in raw and '"state"' not in raw:
        raw = raw.replace('\\"', '"')

    session = {
        "cookies": [],
        "origins": [
            {
                "origin": BASE_URL,
                "localStorage": [{"name": "user-storage", "value": raw}],
            }
        ],
    }

    with open("session.json", "w", encoding="utf-8") as f:
        json.dump(session, f, indent=2)

    print("\n[ok] session.json created successfully\n")


def extract_section(page: Page, title: str) -> tuple[str, list[str]]:
    containers = page.locator("div.flex.flex-col.gap-4, div.flex.flex-col.gap-y-4").all()

    for container in containers:
        heading = container.locator("span.font-semibold.text-lg")
        if heading.count() == 0:
            continue
        if heading.first.inner_text().strip() != title:
            continue

        badge = container.locator("span.styles__ModernBadgeStyles\\.label")
        count = badge.first.inner_text().strip() if badge.count() > 0 else "0"

        names: list[str] = []
        name_els = container.locator("span.text-\\[10px\\]").all()
        names.extend([n.inner_text().strip() for n in name_els if n.inner_text().strip()])

        img_els = container.locator("img").all()
        for img in img_els:
            alt = img.get_attribute("alt")
            if alt and alt.strip() and alt not in names:
                names.append(alt.strip())

        names = list(dict.fromkeys(names))
        return count, names

    return "0", []


def scrape_event(page: Page, url: str, section_id: str) -> dict[str, Any]:
    page.goto(url)
    page.wait_for_load_state("networkidle")
    sleep_random(DELAY_AFTER_NAVIGATION)

    def text(selector: str, default: str = "") -> str:
        el = page.query_selector(selector)
        return el.inner_text().strip() if el else default

    def texts(selector: str) -> list[str]:
        return [e.inner_text().strip() for e in page.query_selector_all(selector)]

    name = text("h3.text-2xl")
    description = text("p.text-sm.text-\\[\\#667085\\]")

    date_spans = texts("span.text-sm.font-semibold.text-\\[\\#6941C6\\]")
    date_start = date_spans[0] if len(date_spans) > 0 else ""
    date_end = date_spans[1] if len(date_spans) > 1 else ""

    banner_url = ""
    banner_el = page.locator("img[alt='event']")
    if banner_el.count() > 0:
        banner_url = banner_el.first.get_attribute("src") or ""

    location = ""
    loc_heading = page.locator("h5.font-semibold.text-lg", has_text="Location")
    if loc_heading.count() > 0:
        loc_parent = loc_heading.first.locator("..")
        loc_span = loc_parent.locator("span.text-sm")
        if loc_span.count() > 0:
            location = loc_span.first.inner_text().strip()

    hosts_count, hosts = extract_section(page, "Hosts")
    organizers_count, organizers = extract_section(page, "Organizers")
    attendees_count, attendees = extract_section(page, "Attendees")
    missed_count, missed = extract_section(page, "Missed")

    def fmt_people(names: list[str], count: str) -> str:
        if names:
            return ", ".join(names)
        if count and count != "0":
            return f"(count: {count})"
        return "0"

    reported_by = ""
    makers_rated = ""
    meta_spans = page.query_selector_all("span.text-\\[\\#575757\\].text-xs")
    if len(meta_spans) > 0:
        reported_by = meta_spans[0].inner_text().strip()
    if len(meta_spans) > 1:
        makers_rated = meta_spans[1].inner_text().strip()

    ratings: dict[str, str] = {}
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

    photo_urls: list[str] = []
    photo_rows = page.locator("div.flex.gap-6.items-center").all()
    for photo_row in photo_rows:
        a_tag = photo_row.locator("a[href*='appbucket-hoomans']")
        if a_tag.count() > 0:
            href = a_tag.first.get_attribute("href") or ""
            if href:
                photo_urls.append(href)

    return {
        "Section ID": section_id,
        "Event Name": name,
        "Description": description,
        "Start": date_start,
        "End": date_end,
        "Location": location,
        "Reported By": reported_by,
        "Banner URL": banner_url,
        "Makers Rated": makers_rated,
        "Hosts (#)": hosts_count,
        "Hosts": fmt_people(hosts, hosts_count),
        "Organizers (#)": organizers_count,
        "Organizers": fmt_people(organizers, organizers_count),
        "Attendees (#)": attendees_count,
        "Attendees": fmt_people(attendees, attendees_count),
        "Missed (#)": missed_count,
        "Missed": fmt_people(missed, missed_count),
        "Overall Rating": ratings.get("Overall", ""),
        "Learning Rating": ratings.get("Learning", ""),
        "Networking Rating": ratings.get("Networking / Community", ""),
        "Organization Rating": ratings.get("Organization / Host", ""),
        "Photo URLs": photo_urls,
        "URL": url,
    }


def export_excel(data: list[dict[str, Any]], filename: str) -> None:
    if not data:
        print("[!] No data to export.")
        return

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Events"

    headers = list(data[0].keys())
    ws.append(headers)

    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="6941C6")

    for row in data:
        formatted_row: list[Any] = []
        for h in headers:
            val = row.get(h, "")
            if isinstance(val, list):
                val = ", ".join(val)
            formatted_row.append(val)
        ws.append(formatted_row)

    for col in ws.columns:
        max_len = max((len(str(c.value or "")) for c in col), default=10)
        ws.column_dimensions[col[0].column_letter].width = min(max_len + 4, 80)

    ws.freeze_panes = "A2"
    wb.save(filename)
    print(f"\n[ok] Saved {len(data)} events -> {filename}")


def export_dashboard(data: list[dict[str, Any]], filename: str, section_id: str) -> None:
    rows = []
    for item in data:
        banner_local = to_web_path(str(item.get("Banner Local", "")))
        photos = [to_web_path(photo) for photo in item.get("Local Photos", [])]
        rows.append(
            {
                "event": str(item.get("Event Name", "")),
                "description": str(item.get("Description", "")),
                "location": str(item.get("Location", "")),
                "start": str(item.get("Start", "")),
                "end": str(item.get("End", "")),
                "attendees": parse_count(item.get("Attendees (#)")),
                "hosts": str(item.get("Hosts", "")),
                "organizers": str(item.get("Organizers", "")),
                "url": str(item.get("URL", "")),
                "banner": banner_local,
                "photos": photos,
            }
        )

    dashboard_path = Path(filename)
    data_path = dashboard_path.with_name(f"{dashboard_path.stem}_data.js")
    data_file_name = data_path.name
    section_label = section_id or "N/A"
    dashboard_html = f"""<!DOCTYPE html>
<html lang=\"en\">
<head>
  <meta charset=\"utf-8\" />
  <meta name=\"viewport\" content=\"width=device-width, initial-scale=1\" />
  <title>Koottam Events Dashboard</title>
  <style>
    :root {{
      --bg: #f6f8fb;
      --panel: #ffffff;
      --ink: #132238;
      --muted: #5a6b82;
      --brand: #1479ff;
      --accent: #00b894;
      --line: #d9e1ec;
      --warm: #ff8a3d;
    }}
    * {{ box-sizing: border-box; }}
    body {{
      margin: 0;
      font-family: "Segoe UI", "Trebuchet MS", sans-serif;
      color: var(--ink);
      background:
        radial-gradient(circle at 90% 10%, #d7e8ff 0%, transparent 35%),
        radial-gradient(circle at 20% 90%, #dcfff4 0%, transparent 40%),
        var(--bg);
      min-height: 100vh;
    }}
    .wrap {{ max-width: 1200px; margin: 0 auto; padding: 28px 20px 40px; }}
    .hero {{
      background: linear-gradient(110deg, #0f3d7a, #1479ff 60%, #00b894);
      color: #fff;
      border-radius: 20px;
      padding: 26px;
      box-shadow: 0 10px 35px rgba(20, 121, 255, 0.26);
    }}
    .hero h1 {{ margin: 0 0 8px; font-size: 30px; }}
    .hero p {{ margin: 0; opacity: 0.92; }}
    .cards {{
      margin-top: 18px;
      display: grid;
      grid-template-columns: repeat(auto-fit, minmax(200px, 1fr));
      gap: 12px;
    }}
    .card {{ background: var(--panel); border: 1px solid var(--line); border-radius: 14px; padding: 14px; }}
    .label {{ color: var(--muted); font-size: 12px; text-transform: uppercase; letter-spacing: 0.06em; }}
    .value {{ font-size: 24px; font-weight: 700; margin-top: 6px; }}
    .row {{ margin-top: 18px; display: grid; grid-template-columns: 1fr 1fr; gap: 14px; }}
    .panel {{ background: var(--panel); border: 1px solid var(--line); border-radius: 14px; padding: 14px; }}
    .panel h2 {{ margin: 0 0 12px; font-size: 18px; }}
    .chart-item {{ margin-bottom: 10px; }}
    .chart-head {{ display: flex; justify-content: space-between; gap: 10px; font-size: 13px; }}
    .bar {{ height: 8px; border-radius: 999px; background: #e7eef8; margin-top: 6px; overflow: hidden; }}
    .bar > span {{ display: block; height: 100%; background: linear-gradient(90deg, var(--brand), var(--warm)); }}
    .toolbar {{ display: flex; gap: 10px; flex-wrap: wrap; margin-bottom: 12px; }}
    .toolbar input {{
      border: 1px solid var(--line);
      border-radius: 10px;
      padding: 9px 11px;
      font-size: 14px;
      min-width: 180px;
      background: #fff;
    }}
    table {{ width: 100%; border-collapse: collapse; font-size: 13px; }}
    th, td {{ text-align: left; border-bottom: 1px solid var(--line); padding: 9px 7px; vertical-align: top; }}
    th {{ color: var(--muted); font-weight: 600; font-size: 12px; text-transform: uppercase; letter-spacing: 0.04em; }}
    .thumb {{ width: 56px; height: 38px; object-fit: cover; border-radius: 6px; border: 1px solid var(--line); }}
    .link {{ color: var(--brand); text-decoration: none; font-weight: 600; }}
    .muted {{ color: var(--muted); font-size: 12px; }}
    @media (max-width: 900px) {{
      .row {{ grid-template-columns: 1fr; }}
    }}
  </style>
</head>
<body>
  <div class=\"wrap\">
    <section class=\"hero\">
      <h1>Koottam Event Dashboard</h1>
      <p>Section ID: {html.escape(section_label)} | Auto-generated after scraping</p>
    </section>

    <section class=\"cards\">
      <article class=\"card\"><div class=\"label\">Total Events</div><div id=\"totalEvents\" class=\"value\">0</div></article>
      <article class=\"card\"><div class=\"label\">Total Attendees</div><div id=\"totalAttendees\" class=\"value\">0</div></article>
      <article class=\"card\"><div class=\"label\">Avg Attendees/Event</div><div id=\"avgAttendees\" class=\"value\">0</div></article>
      <article class=\"card\"><div class=\"label\">Top Event</div><div id=\"topEvent\" class=\"value\" style=\"font-size:18px;\">N/A</div></article>
    </section>

    <section class=\"row\">
      <article class=\"panel\">
        <h2>Top Attendance</h2>
        <div id=\"topAttendance\"></div>
      </article>

      <article class=\"panel\">
        <h2>Events Table</h2>
        <div class=\"toolbar\">
          <input id=\"searchInput\" type=\"text\" placeholder=\"Search event or location\" />
          <input id=\"minAttendees\" type=\"number\" min=\"0\" value=\"0\" placeholder=\"Min attendees\" />
        </div>
        <div style=\"overflow:auto; max-height:420px;\">
          <table>
            <thead>
              <tr>
                <th>Event</th>
                <th>Date</th>
                <th>Location</th>
                <th>Attendees</th>
                <th>Banner</th>
                <th>Link</th>
              </tr>
            </thead>
            <tbody id=\"eventsBody\"></tbody>
          </table>
        </div>
      </article>
    </section>
        <p class=\"muted\">Tip: open this file directly in your browser. It loads the scraped data from the companion JS file.</p>
  </div>

    <script src=\"{data_file_name}\"></script>
  <script>
        const rows = Array.isArray(window.KOOTTAM_EVENTS) ? window.KOOTTAM_EVENTS : [];
    const body = document.getElementById('eventsBody');
    const searchInput = document.getElementById('searchInput');
    const minInput = document.getElementById('minAttendees');
    const totalEventsEl = document.getElementById('totalEvents');
    const totalAttendeesEl = document.getElementById('totalAttendees');
    const avgAttendeesEl = document.getElementById('avgAttendees');
    const topEventEl = document.getElementById('topEvent');
    const topAttendanceEl = document.getElementById('topAttendance');

    function esc(value) {{
      return String(value || '').replace(/[&<>'\"]/g, (c) => ({{
        '&': '&amp;', '<': '&lt;', '>': '&gt;', "'": '&#39;', '"': '&quot;'
      }})[c]);
    }}

    function renderSummary(filtered) {{
      const totalEvents = filtered.length;
      const totalAttendees = filtered.reduce((sum, row) => sum + (row.attendees || 0), 0);
      const avgAttendees = totalEvents ? (totalAttendees / totalEvents).toFixed(2) : '0';

      let topEvent = 'N/A';
      if (totalEvents) {{
        topEvent = filtered.reduce((best, row) => (row.attendees > best.attendees ? row : best), filtered[0]).event;
      }}

      totalEventsEl.textContent = String(totalEvents);
      totalAttendeesEl.textContent = String(totalAttendees);
      avgAttendeesEl.textContent = String(avgAttendees);
      topEventEl.textContent = topEvent;
    }}

    function renderTopAttendance(filtered) {{
      const topRows = [...filtered].sort((a, b) => b.attendees - a.attendees).slice(0, 8);
      const maxAttendees = topRows.reduce((max, row) => Math.max(max, row.attendees), 0);

      if (!topRows.length) {{
        topAttendanceEl.innerHTML = '<div class="muted">No matching events</div>';
        return;
      }}

      topAttendanceEl.innerHTML = topRows.map((row) => {{
        const width = maxAttendees ? ((row.attendees / maxAttendees) * 100).toFixed(1) : '0';
        return `
          <div class="chart-item">
            <div class="chart-head"><span>${{esc(row.event).slice(0, 40)}}</span><strong>${{row.attendees}}</strong></div>
            <div class="bar"><span style="width:${{width}}%"></span></div>
          </div>
        `;
      }}).join('');
    }}

    function renderTable(filtered) {{
      if (!filtered.length) {{
        body.innerHTML = '<tr><td colspan="6" class="muted">No matching events</td></tr>';
        return;
      }}

      body.innerHTML = filtered.map((r) => `
        <tr>
          <td><strong>${{esc(r.event)}}</strong><br><span class="muted">${{esc(r.description).slice(0, 80)}}</span></td>
          <td>${{esc(r.start)}}<br><span class="muted">${{esc(r.end)}}</span></td>
          <td>${{esc(r.location)}}</td>
          <td><strong>${{r.attendees}}</strong></td>
          <td>${{r.banner ? `<img class="thumb" src="${{esc(r.banner)}}" alt="banner" />` : '<span class="muted">No image</span>'}}</td>
          <td><a class="link" href="${{esc(r.url)}}" target="_blank" rel="noopener">Open</a></td>
        </tr>
      `).join('');
    }}

    function renderAll() {{
      const q = searchInput.value.trim().toLowerCase();
      const min = Number(minInput.value || 0);
      const filtered = rows.filter((r) => {{
        const hay = `${{r.event}} ${{r.location}}`.toLowerCase();
        return hay.includes(q) && r.attendees >= min;
      }});

      renderSummary(filtered);
      renderTopAttendance(filtered);
      renderTable(filtered);
    }}

    searchInput.addEventListener('input', renderAll);
    minInput.addEventListener('input', renderAll);
    renderAll();
  </script>
</body>
</html>
"""

    with open(data_path, "w", encoding="utf-8") as f:
        f.write("window.KOOTTAM_EVENTS = ")
        json.dump(rows, f, ensure_ascii=False, indent=2)
        f.write(";\n")

    with open(filename, "w", encoding="utf-8") as f:
        f.write(dashboard_html)

    print(f"[ok] Saved HTML dashboard -> {filename}")


def get_event_urls(page: Page) -> list[str]:
    print("\n" + "=" * 60)
    print("COLLECTING EVENT URLs")
    print("=" * 60)

    all_urls: list[str] = []

    page.goto(LIST_URL)
    page.wait_for_load_state("networkidle")
    sleep_random(DELAY_AFTER_NAVIGATION)

    page.locator("div.px-3.py-2", has_text="Past").click()
    page.wait_for_load_state("networkidle")
    sleep_random(DELAY_AFTER_NAVIGATION)

    page_num = 1
    while True:
        print(f"\n  Page {page_num}:")
        rows = page.locator("tbody tr").all()
        print(f"  -> {len(rows)} rows found")

        row_count = len(rows)
        for i in range(row_count):
            rows = page.locator("tbody tr").all()
            if i >= len(rows):
                break

            row = rows[i]
            name_el = row.locator("span.font-medium")
            name = name_el.first.inner_text().strip() if name_el.count() > 0 else f"Row {i + 1}"

            view_btn = row.locator("button", has_text="View")
            complete_btn = row.locator("button", has_text="Complete")

            if view_btn.count() == 0 and complete_btn.count() == 0:
                print(f"    - Skipping '{name}' (no action button found)")
                continue
            if complete_btn.count() > 0:
                print(f"    - Skipping '{name}' (report not submitted)")
                continue

            try:
                row.click()
                page.wait_for_load_state("networkidle")
                sleep_random((0.8, 1.5))
                current_url = page.url

                if current_url and current_url != LIST_URL and current_url not in all_urls:
                    all_urls.append(current_url)
                    print(f"    + '{name}' -> {current_url}")
                else:
                    print(f"    ? '{name}' -> URL did not change")
            except Exception as exc:
                print(f"    [!] '{name}' failed: {exc}")

            page.go_back()
            page.wait_for_load_state("networkidle")
            sleep_random(DELAY_AFTER_NAVIGATION)

            page.locator("div.px-3.py-2", has_text="Past").click()
            page.wait_for_load_state("networkidle")
            sleep_random((0.5, 1))

            for _ in range(page_num - 1):
                page.locator("button", has_text="Next").click()
                page.wait_for_load_state("networkidle")
                sleep_random((0.5, 1))

        next_btn = page.locator("button", has_text="Next")
        if next_btn.count() > 0 and next_btn.is_enabled():
            next_btn.click()
            page.wait_for_load_state("networkidle")
            sleep_random(DELAY_BETWEEN_PAGES)
            page_num += 1
        else:
            print("\n  No more pages.")
            break

    print(f"\n[ok] Collected {len(all_urls)} event URLs total")
    return all_urls


def run_scraper(section_id: str, headless: bool, slow_mo: int, use_url_cache: bool) -> int:
    section_safe = safe_filename(section_id) if section_id else ""

    output_file = f"events_{section_safe}.xlsx" if section_safe else "events.xlsx"
    dashboard_file = f"dashboard_{section_safe}.html" if section_safe else "dashboard.html"
    urls_file = f"event_urls_{section_safe}.txt" if section_safe else "event_urls.txt"
    photos_root = Path("photos") / section_safe if section_safe else Path("photos")
    photos_root.mkdir(parents=True, exist_ok=True)

    if not os.path.exists("session.json"):
        build_session()

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=headless, slow_mo=slow_mo)
        context = browser.new_context(
            storage_state="session.json",
            viewport={"width": 1280, "height": 800},
        )
        page = context.new_page()

        print("\nOpening site...")
        page.goto(BASE_URL)
        page.wait_for_load_state("networkidle")
        sleep_random((1, 2))

        if "login" in page.url.lower() or "signin" in page.url.lower():
            print("\n[x] Session expired or invalid.")
            print("    Delete session.json and run again to re-enter your token.")
            browser.close()
            return 1

        print("[ok] Logged in successfully")

        if use_url_cache and os.path.exists(urls_file):
            print(f"\n[cache] Found {urls_file} -> loading URLs")
            with open(urls_file, "r", encoding="utf-8") as f:
                urls = [line.strip() for line in f if line.strip()]
            print(f"[ok] Loaded {len(urls)} URLs")
        else:
            print("\n[scrape] No URL cache found (or disabled), scraping fresh")
            urls = get_event_urls(page)
            if not urls:
                print("\n[x] No event URLs found.")
                browser.close()
                return 1
            with open(urls_file, "w", encoding="utf-8") as f:
                f.write("\n".join(urls))
            print(f"[save] Saved {len(urls)} URLs -> {urls_file}")

        print("\n" + "=" * 60)
        print("SCRAPING EVENT PAGES")
        print("=" * 60)

        all_data: list[dict[str, Any]] = []
        failed: list[str] = []

        for i, url in enumerate(urls, start=1):
            print(f"\n  [{i}/{len(urls)}] {url}")
            try:
                data = scrape_event(page, url, section_id=section_id or "N/A")
                event_name_safe = safe_filename(data["Event Name"] or f"event_{i}")
                event_dir = photos_root / event_name_safe
                event_dir.mkdir(parents=True, exist_ok=True)

                local_photos: list[str] = []

                if data.get("Banner URL"):
                    ext = get_extension(str(data["Banner URL"]))
                    banner_path = event_dir / f"banner.{ext}"
                    print("    -> Downloading banner...")
                    if download_file(context, str(data["Banner URL"]), banner_path):
                        data["Banner Local"] = str(banner_path)

                for idx, photo_url in enumerate(data.get("Photo URLs", []), start=1):
                    ext = get_extension(photo_url)
                    file_path = event_dir / f"photo_{idx}.{ext}"
                    print(f"    -> Photo {idx}")
                    if download_file(context, photo_url, file_path):
                        local_photos.append(str(file_path))

                data["Local Photos"] = local_photos
                all_data.append(data)

                print(f"  [ok] '{data['Event Name']}' - {data['Attendees (#)']} attendees")
            except Exception as exc:
                print(f"  [!] Failed: {exc}")
                failed.append(url)

            sleep_random(DELAY_BETWEEN_EVENTS)

        browser.close()

    print("\n" + "=" * 60)
    print("EXPORTING")
    print("=" * 60)
    export_excel(all_data, filename=output_file)
    export_dashboard(all_data, filename=dashboard_file, section_id=section_id)

    if failed:
        print(f"\n[!] {len(failed)} events failed to scrape:")
        for failed_url in failed:
            print(f"    {failed_url}")

    print("\nDone")
    return 0


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Koottam event scraper")
    parser.add_argument("--section-id", default=None, help="Section ID for tagging output files and rows")
    parser.add_argument("--headless", action="store_true", help="Run browser in headless mode")
    parser.add_argument("--slow-mo", type=int, default=300, help="Delay between Playwright actions in milliseconds")
    parser.add_argument("--no-url-cache", action="store_true", help="Always rescrape event URLs instead of using cache")
    return parser.parse_args()


def main() -> int:
    args = parse_args()
    section_id = args.section_id

    if section_id is None:
        section_id = input("Enter section ID (press Enter to skip): ").strip()

    return run_scraper(
        section_id=section_id,
        headless=args.headless,
        slow_mo=args.slow_mo,
        use_url_cache=not args.no_url_cache,
    )


if __name__ == "__main__":
    raise SystemExit(main())
