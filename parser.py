import io
import json
import os
import re
from datetime import datetime, timedelta, timezone
from urllib.parse import urljoin

import requests
from bs4 import BeautifulSoup
from docx import Document

PAGE_URL = "https://portal.novsu.ru/univer/timetable/spo/i.1473214//?id=2494286"
TARGET_GROUP = "6993"
START_DATE = "2026-09-01"
HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
                  "(KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36"
}


def detect_week_from_html(html: str):
    text = BeautifulSoup(html, "html.parser").get_text(" ", strip=True).lower()
    m = re.search(r"(верхн\w*|нижн\w*)\s+недел", text)
    if m:
        return "lower" if m.group(1).startswith("нижн") else "upper"
    return None


def find_docx_links(html: str, base_url: str):
    soup = BeautifulSoup(html, "html.parser")
    found = {}
    date_re = re.compile(r"(\d{2})\.(\d{2})\.(\d{4})")

    for a in soup.find_all("a", href=True):
        href = a["href"]
        text = a.get_text(" ", strip=True)
        combined = f"{text} {href}"

        if ".docx" not in combined.lower():
            continue

        m = date_re.search(combined)
        if not m:
            continue

        day, month, year = m.groups()
        date_key = f"{year}-{month}-{day}"
        if date_key >= START_DATE:
            found[date_key] = urljoin(base_url, href)

    sorted_keys = sorted(found.keys(), reverse=True)
    return [(k, found[k]) for k in sorted_keys]


def parse_docx(content: bytes):
    doc = Document(io.BytesIO(content))

    full_header = " ".join(p.text for p in doc.paragraphs).lower()
    week_type = None
    if "нижн" in full_header:
        week_type = "lower"
    elif "верхн" in full_header:
        week_type = "upper"

    group_changes = {}
    for table in doc.tables:
        for row in table.rows:
            cells = [c.text.strip().replace("\n", " ") for c in row.cells]
            if len(cells) < 4:
                continue

            group_cell = cells[0]
            if not re.search(rf"\b{TARGET_GROUP}\b", group_cell):
                continue

            pair_cell = cells[1]
            original = cells[2]
            change_text = cells[3]
            room = cells[4] if len(cells) > 4 else ""

            pair_nums = re.findall(r"[1-6]", pair_cell)
            for p in pair_nums:
                group_changes[p] = {
                    "original": original,
                    "change": change_text,
                    "room": room
                }

    return group_changes, week_type


def load_existing():
    if os.path.exists("changes.json"):
        try:
            with open("changes.json", "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            pass
    return {}


def main():
    msk = timezone(timedelta(hours=3))
    now_dt = datetime.now(msk)
    now_str = now_dt.strftime("%d.%m.%Y %H:%M")
    today_key = now_dt.strftime("%Y-%m-%d")
    recent_cutoff = (now_dt - timedelta(days=7)).strftime("%Y-%m-%d")

    existing = load_existing()
    changes = existing.get("changes", {})
    week_overrides = existing.get("week_overrides", {})
    processed = set(existing.get("processed_dates", []))

    resp = requests.get(PAGE_URL, headers=HEADERS, timeout=25)
    resp.raise_for_status()

    page_week = detect_week_from_html(resp.text)
    links = find_docx_links(resp.text, PAGE_URL)

    downloaded = 0
    for date_key, url in links:
        # Старые уже разобранные файлы не качаем повторно; свежие (последние 7 дней и будущие) всегда обновляем
        if date_key in processed and date_key < recent_cutoff:
            continue

        try:
            r = requests.get(url, headers=HEADERS, timeout=25)
            r.raise_for_status()
            day_changes, week_type = parse_docx(r.content)
            downloaded += 1
            processed.add(date_key)

            if day_changes:
                changes[date_key] = day_changes
            elif date_key in changes:
                del changes[date_key]

            if week_type:
                week_overrides[date_key] = week_type
        except Exception as e:
            print(f"Ошибка при обработке {date_key} ({url}): {e}")

    week_anchor = None
    if week_overrides:
        latest_date = sorted(week_overrides.keys(), reverse=True)[0]
        week_anchor = {
            "date": latest_date,
            "type": week_overrides[latest_date],
            "source": "docx"
        }
    elif page_week:
        week_anchor = {
            "date": today_key,
            "type": page_week,
            "source": "site"
        }

    output = {
        "updated_at": now_str,
        "week_anchor": week_anchor,
        "changes": changes,
        "week_overrides": week_overrides,
        "processed_dates": sorted(processed)
    }

    with open("changes.json", "w", encoding="utf-8") as f:
        json.dump(output, f, ensure_ascii=False, indent=2)

    print(
        f"Готово! Всего ссылок с {START_DATE}: {len(links)}, "
        f"скачано сейчас: {downloaded}, дней с заменами для {TARGET_GROUP}: {len(changes)}"
    )


if __name__ == "__main__":
    main()
