import io
import json
import os
import re
from datetime import datetime, timedelta, timezone
from urllib.parse import unquote, urljoin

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

MONTHS_RU = {
    "январ": 1, "феврал": 2, "март": 3, "апрел": 4,
    "ма": 5, "июн": 6, "июл": 7, "август": 8,
    "сентябр": 9, "октябр": 10, "ноябр": 11, "декабр": 12
}

FOLDER_MONTHS = (
    "сентябр", "октябр", "ноябр", "декабр",
    "январ", "феврал", "март", "апрел", "май", "мая", "июн"
)


def extract_date(text: str, default_year: int):
    if not text:
        return None
    s = unquote(text).lower()

    m = re.search(r"(?<!\d)(\d{1,2})[.\-/](\d{1,2})[.\-/](\d{2,4})(?!\d)", s)
    if m:
        day, month, year = int(m.group(1)), int(m.group(2)), int(m.group(3))
        if year < 100:
            year += 2000
        if 1 <= month <= 12 and 1 <= day <= 31:
            return f"{year:04d}-{month:02d}-{day:02d}"

    m2 = re.search(r"(?<!\d)(\d{1,2})\s+([а-яё]+)(?:\s+(\d{4}))?", s)
    if m2:
        day = int(m2.group(1))
        mon_word = m2.group(2)
        year = int(m2.group(3)) if m2.group(3) else default_year
        for prefix, month in MONTHS_RU.items():
            if mon_word.startswith(prefix):
                if 1 <= day <= 31:
                    return f"{year:04d}-{month:02d}-{day:02d}"
                break

    return None


def find_month_folders(html: str, base_url: str):
    """Ищет ссылки на папки месяцев ('Сентябрь', 'Октябрь', 'Ноябрь' и т.д.)."""
    soup = BeautifulSoup(html, "html.parser")
    folders = []
    seen = {base_url}

    for a in soup.find_all("a", href=True):
        href = a["href"].strip()
        text = a.get_text(" ", strip=True)
        low_text = text.lower()
        low_href = href.lower()

        if not href or href.startswith("#") or href.startswith("javascript:"):
            continue
        if any(ext in low_href for ext in [".docx", ".doc", ".xls", ".xlsx", ".pdf", "/file/"]):
            continue

        # Текст ссылки содержит название месяца (например "Октябрь", "Октябрь 2026") и не является конкретной датой
        if any(m in low_text for m in FOLDER_MONTHS) and not re.search(r"\d{1,2}\.\d{1,2}", low_text):
            full_url = urljoin(base_url, href)
            if full_url not in seen and "novsu.ru" in full_url:
                seen.add(full_url)
                folders.append((text, full_url))

    return folders


def find_candidate_links(html: str, base_url: str, default_year: int):
    soup = BeautifulSoup(html, "html.parser")
    candidates = []
    seen_urls = set()

    for a in soup.find_all("a", href=True):
        href = a["href"].strip()
        if not href or href.startswith("#") or href.startswith("javascript:"):
            continue

        full_url = urljoin(base_url, href)
        if full_url in seen_urls:
            continue

        text = a.get_text(" ", strip=True)
        low_href = href.lower()
        low_text = text.lower()

        if any(ext in low_href or ext in low_text for ext in [".xls", ".xlsx", ".pdf", ".jpg", ".png", ".zip"]):
            continue

        date_key = extract_date(text, default_year) or extract_date(href, default_year)
        is_file_link = ("/file/" in low_href) or (".docx" in low_href) or (".docx" in low_text) or ("download" in low_href)

        if date_key or is_file_link:
            seen_urls.add(full_url)
            candidates.append((date_key, full_url, text))

    return candidates


def parse_docx(content: bytes, default_year: int):
    if not content[:2] == b"PK":
        return None, None, None

    doc = Document(io.BytesIO(content))

    full_header = " ".join(p.text for p in doc.paragraphs).strip()
    low_header = full_header.lower()

    doc_date = extract_date(full_header, default_year)

    week_type = None
    if "нижн" in low_header:
        week_type = "lower"
    elif "верхн" in low_header:
        week_type = "upper"

    group_changes = {}
    for table in doc.tables:
        for row in table.rows:
            cells = [c.text.strip().replace("\n", " ") for c in row.cells]
            if len(cells) < 4:
                continue

            group_cell = cells[0]
            if TARGET_GROUP not in group_cell:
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

    return group_changes, week_type, doc_date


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
    default_year = now_dt.year
    recent_cutoff = (now_dt - timedelta(days=7)).strftime("%Y-%m-%d")

    existing = load_existing()
    changes = existing.get("changes", {})
    week_overrides = existing.get("week_overrides", {})
    processed = set(existing.get("processed_dates", []))

    resp = requests.get(PAGE_URL, headers=HEADERS, timeout=25)
    resp.raise_for_status()

    # Собираем ссылки с главной страницы + со всех найденных папок месяцев
    all_candidates = find_candidate_links(resp.text, PAGE_URL, default_year)
    seen_candidate_urls = {u for _, u, _ in all_candidates}

    folders = find_month_folders(resp.text, PAGE_URL)
    print(f"Найдено папок месяцев: {len(folders)} -> {[name for name, _ in folders]}")

    for folder_name, folder_url in folders:
        try:
            fr = requests.get(folder_url, headers=HEADERS, timeout=25)
            fr.raise_for_status()
            sub_candidates = find_candidate_links(fr.text, folder_url, default_year)
            for item in sub_candidates:
                if item[1] not in seen_candidate_urls:
                    seen_candidate_urls.add(item[1])
                    all_candidates.append(item)
        except Exception as e:
            print(f"Ошибка при открытии папки '{folder_name}' ({folder_url}): {e}")

    print(f"Всего найдено ссылок-кандидатов: {len(all_candidates)}")

    downloaded = 0
    for link_date, url, link_text in all_candidates:
        if link_date and link_date < START_DATE:
            continue
        if link_date and link_date in processed and link_date < recent_cutoff:
            continue

        try:
            r = requests.get(url, headers=HEADERS, timeout=25)
            r.raise_for_status()

            cd = r.headers.get("Content-Disposition", "")
            cd_date = extract_date(cd, default_year)

            day_changes, week_type, doc_date = parse_docx(r.content, default_year)
            if day_changes is None:
                continue

            final_date = link_date or cd_date or doc_date
            if not final_date or final_date < START_DATE:
                continue

            downloaded += 1
            processed.add(final_date)

            if day_changes:
                changes[final_date] = day_changes
            elif final_date in changes:
                del changes[final_date]

            if week_type:
                week_overrides[final_date] = week_type

        except Exception as e:
            print(f"Ошибка при обработке {url} ({link_text}): {e}")

    week_anchor = None
    if week_overrides:
        latest_date = sorted(week_overrides.keys(), reverse=True)[0]
        week_anchor = {
            "date": latest_date,
            "type": week_overrides[latest_date],
            "source": "docx"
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
        f"Готово! Скачано .docx: {downloaded}, всего дат: {len(processed)}, "
        f"дней с заменами для {TARGET_GROUP}: {len(changes)}, неделя: {week_anchor}"
    )


if __name__ == "__main__":
    main()
