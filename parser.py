import io
import json
import re
from datetime import datetime, timedelta, timezone
from urllib.parse import urljoin

import requests
from bs4 import BeautifulSoup
from docx import Document

PAGE_URL = "https://portal.novsu.ru/univer/timetable/spo/i.1473214//?id=2494286"
TARGET_GROUP = "6993"
HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
                  "(KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36"
}


def detect_week_from_html(html: str):
    """Ищет упоминание текущей (верхней/нижней) недели прямо на странице НовГУ."""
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
        found[date_key] = urljoin(base_url, href)

    sorted_keys = sorted(found.keys(), reverse=True)[:12]
    return [(k, found[k]) for k in sorted_keys]


def parse_docx(content: bytes):
    doc = Document(io.BytesIO(content))

    # Читаем верхнюю/нижнюю неделю из текста документа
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


def main():
    msk = timezone(timedelta(hours=3))
    now_dt = datetime.now(msk)
    now_str = now_dt.strftime("%d.%m.%Y %H:%M")
    today_key = now_dt.strftime("%Y-%m-%d")

    resp = requests.get(PAGE_URL, headers=HEADERS, timeout=25)
    resp.raise_for_status()

    page_week = detect_week_from_html(resp.text)
    links = find_docx_links(resp.text, PAGE_URL)

    changes = {}
    week_overrides = {}

    for date_key, url in links:
        try:
            r = requests.get(url, headers=HEADERS, timeout=25)
            r.raise_for_status()
            day_changes, week_type = parse_docx(r.content)
            if day_changes:
                changes[date_key] = day_changes
            if week_type:
                week_overrides[date_key] = week_type
        except Exception as e:
            print(f"Ошибка при обработке {date_key} ({url}): {e}")

    # Выбираем самую свежую точку опоры для расчёта верхней/нижней недели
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
        "week_overrides": week_overrides
    }

    with open("changes.json", "w", encoding="utf-8") as f:
        json.dump(output, f, ensure_ascii=False, indent=2)

    print(f"Готово! Файлов: {len(links)}, дней с заменами: {len(changes)}, неделя: {week_anchor}")


if __name__ == "__main__":
    main()
