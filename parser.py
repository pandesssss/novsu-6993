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

    # Берём последние 10 дат, чтобы не качать весь архив
    sorted_keys = sorted(found.keys(), reverse=True)[:10]
    return [(k, found[k]) for k in sorted_keys]


def parse_docx(content: bytes):
    doc = Document(io.BytesIO(content))

    # Проверяем, указана ли в заголовке верхняя/нижняя неделя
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
            # Ищем 6993 даже в записях вида "6993+92" или "6991, 6993"
            if not re.search(rf"\b{TARGET_GROUP}\b", group_cell):
                continue

            pair_cell = cells[1]
            original = cells[2]
            change_text = cells[3]
            room = cells[4] if len(cells) > 4 else ""

            # Если указано несколько пар (например, "1, 2" или "1-2")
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
    now_str = datetime.now(msk).strftime("%d.%m.%Y %H:%M")

    resp = requests.get(PAGE_URL, headers=HEADERS, timeout=25)
    resp.raise_for_status()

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

    output = {
        "updated_at": now_str,
        "changes": changes,
        "week_overrides": week_overrides
    }

    with open("changes.json", "w", encoding="utf-8") as f:
        json.dump(output, f, ensure_ascii=False, indent=2)

    print(f"Готово! Обработано файлов: {len(links)}, найдено дней с заменами: {len(changes)}")


if __name__ == "__main__":
    main()
