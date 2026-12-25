import io
import json
import os
import re
import tempfile
from datetime import datetime, timedelta, timezone
from urllib.parse import unquote, urljoin, urlparse

import requests
from bs4 import BeautifulSoup
from docx import Document

PAGE_URL = "https://portal.novsu.ru/univer/timetable/spo/i.1473214//?id=1473211"
TARGET_GROUP = "6993"
START_DATE = "2026-09-01"
CHANGES_FILE = "changes.json"
HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
        "(KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36"
    )
}

MONTH_PREFIXES = (
    ("январ", 1),
    ("феврал", 2),
    ("март", 3),
    ("апрел", 4),
    ("июн", 6),
    ("июл", 7),
    ("август", 8),
    ("сентябр", 9),
    ("октябр", 10),
    ("ноябр", 11),
    ("декабр", 12),
)
MAY_WORDS = {"май", "мая", "мае", "маю", "маем"}

FOLDER_MONTH_RE = re.compile(
    r"(?<![а-яё])(?:сентябр[ьяюем]*|октябр[ьяюем]*|ноябр[ьяюем]*|декабр[ьяюем]*|"
    r"январ[ьяюем]*|феврал[ьяюем]*|март[ауеом]*|апрел[ьяюем]*|ма(?:й|я|е|ю|ем)|июн[ьяюем]*|"
    r"июл[ьяюем]*|август[ауеом]*)(?![а-яё])",
    re.IGNORECASE,
)

GROUP_RE = re.compile(rf"(?<!\d){re.escape(TARGET_GROUP)}(?!\d)")
CANCEL_RE = re.compile(
    r"не\s+будет|отмен(?:а|ы|е|у|ой|ен[аоы]?|ён[аоы]?|и[лвть]|ят)|пар[ы]?\s+нет|заняти[йя]\s+нет",
    re.IGNORECASE,
)
PAIR_RANGE_RE = re.compile(r"([1-6])\s*[-–—]\s*([1-6])")
SKIP_EXTS = (".xls", ".xlsx", ".pdf", ".jpg", ".jpeg", ".png", ".gif", ".zip", ".rar", ".7z")
FOLDER_SKIP_EXTS = (".docx", ".doc", ".xls", ".xlsx", ".pdf", ".zip", ".rar", ".jpg", ".png", "/file/")


def is_novsu_url(url: str) -> bool:
    try:
        host = (urlparse(url).hostname or "").lower()
        return host == "novsu.ru" or host.endswith(".novsu.ru")
    except Exception:
        return False


def make_valid_date(year: int, month: int, day: int):
    try:
        return datetime(year, month, day).strftime("%Y-%m-%d")
    except ValueError:
        return None


def infer_year(month: int, default_year: int, start_date: str = START_DATE) -> int:
    """Определяет год для даты без явного года с учётом учебного года."""
    try:
        start_year, start_month, _ = (int(x) for x in start_date.split("-"))
        if month >= start_month:
            return start_year
        return start_year + 1
    except Exception:
        return default_year


def parse_month_word(word: str):
    w = word.lower().strip(".,;:!?()[]«»\"'")
    if w in MAY_WORDS:
        return 5
    for prefix, month in MONTH_PREFIXES:
        if w.startswith(prefix):
            return month
    return None


def extract_date(text: str, default_year: int, start_date: str = START_DATE):
    if not text:
        return None
    s = unquote(text).lower()

    m = re.search(r"(?<!\d)(\d{1,2})[.\-/](\d{1,2})[.\-/](\d{2,4})(?!\d)", s)
    if m:
        day, month, year = int(m.group(1)), int(m.group(2)), int(m.group(3))
        if year < 100:
            year += 2000
        dt = make_valid_date(year, month, day)
        if dt:
            return dt

    for m2 in re.finditer(r"(?<!\d)(\d{1,2})\s+([а-яё]+)(?:\s+(\d{4}))?(?!\d)", s):
        day = int(m2.group(1))
        month = parse_month_word(m2.group(2))
        if month is None:
            continue
        year = int(m2.group(3)) if m2.group(3) else infer_year(month, default_year, start_date)
        dt = make_valid_date(year, month, day)
        if dt:
            return dt

    return None


def extract_pair_numbers(pair_cell: str):
    """Разворачивает номера и диапазоны пар ('1-3', '1, 2', '2 пара') в список строк."""
    if not pair_cell:
        return []
    nums = set()
    cleaned = pair_cell.replace("\n", " ")

    for m in PAIR_RANGE_RE.finditer(cleaned):
        a, b = int(m.group(1)), int(m.group(2))
        lo, hi = min(a, b), max(a, b)
        for p in range(lo, hi + 1):
            nums.add(p)

    # Убираем уже разобранные диапазоны, потом добираем одиночные цифры 1-6
    rest = PAIR_RANGE_RE.sub(" ", cleaned)
    for m in re.finditer(r"(?<!\d)([1-6])(?!\d)", rest):
        nums.add(int(m.group(1)))

    return [str(p) for p in sorted(nums)]


def is_cancelled_text(*parts: str) -> bool:
    combined = " ".join(p for p in parts if p)
    return bool(CANCEL_RE.search(combined))


def normalize_change_entry(original: str, change_text: str, room: str):
    orig = re.sub(r"\s+", " ", (original or "")).strip()
    ch = re.sub(r"\s+", " ", (change_text or "")).strip()
    rm = re.sub(r"\s+", " ", (room or "")).strip()

    # В python-docx объединённые по горизонтали ячейки дублируют текст
    if ch and rm and ch.lower() == rm.lower():
        if is_cancelled_text(ch):
            ch = ""
        else:
            rm = ""

    cancelled = is_cancelled_text(ch, rm)
    entry = {
        "original": orig,
        "change": ch,
        "room": rm,
    }
    if cancelled:
        entry["cancelled"] = True
    return entry


def normalize_html_response(resp: requests.Response) -> str:
    content_type = (resp.headers.get("Content-Type") or "").lower()
    if "charset=" not in content_type:
        # portal.novsu.ru отдаёт UTF-8; если заголовок без charset, проверяем явно
        try:
            return resp.content.decode("utf-8")
        except UnicodeDecodeError:
            resp.encoding = resp.apparent_encoding or "utf-8"
    return resp.text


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

        if not href or href.startswith(("#", "javascript:", "mailto:", "tel:")):
            continue
        if any(ext in low_href for ext in FOLDER_SKIP_EXTS):
            continue

        if FOLDER_MONTH_RE.search(low_text) and not re.search(r"\d{1,2}[.\-/]\d{1,2}", low_text):
            full_url = urljoin(base_url, href)
            if full_url not in seen and is_novsu_url(full_url):
                seen.add(full_url)
                folders.append((text, full_url))

    return folders


def find_candidate_links(html: str, base_url: str, default_year: int):
    soup = BeautifulSoup(html, "html.parser")
    candidates = []
    seen_urls = set()

    for a in soup.find_all("a", href=True):
        href = a["href"].strip()
        if not href or href.startswith(("#", "javascript:", "mailto:", "tel:")):
            continue

        full_url = urljoin(base_url, href)
        if full_url in seen_urls or not is_novsu_url(full_url):
            continue

        text = a.get_text(" ", strip=True)
        low_href = href.lower()
        low_text = text.lower()

        if any(ext in low_href or ext in low_text for ext in SKIP_EXTS):
            continue

        date_key = extract_date(text, default_year) or extract_date(href, default_year)
        is_file_link = (
            "/file/" in low_href
            or ".docx" in low_href
            or ".docx" in low_text
            or "download" in low_href
        )

        if date_key or is_file_link:
            seen_urls.add(full_url)
            candidates.append((date_key, full_url, text))

    return candidates


def parse_docx(content: bytes, default_year: int):
    if not content or not content.startswith(b"PK"):
        return None, None, None

    doc = Document(io.BytesIO(content))

    header_parts = [p.text for p in doc.paragraphs if p.text and p.text.strip()]
    for section in doc.sections:
        for hdr in (section.header, section.first_page_header):
            if hdr:
                header_parts.extend(p.text for p in hdr.paragraphs if p.text and p.text.strip())

    # Иногда дата или тип недели указаны в верхней строке таблицы (если это не строка группы)
    if doc.tables and doc.tables[0].rows:
        first_row_txt = " ".join(c.text.strip() for c in doc.tables[0].rows[0].cells if c.text.strip())
        if first_row_txt and not GROUP_RE.search(first_row_txt):
            header_parts.append(first_row_txt)

    full_header = " ".join(header_parts).strip()
    low_header = full_header.lower()

    doc_date = extract_date(full_header, default_year)

    week_type = None
    m_week = re.search(r"\b(нижн|верхн)[а-яё]*\s+недел", low_header)
    if m_week:
        week_type = "lower" if m_week.group(1) == "нижн" else "upper"
    else:
        para_header = " ".join(p.text for p in doc.paragraphs if p.text and p.text.strip()).lower()
        if "нижн" in para_header and "верхн" not in para_header:
            week_type = "lower"
        elif "верхн" in para_header and "нижн" not in para_header:
            week_type = "upper"

    group_changes = {}
    for table in doc.tables:
        for row in table.rows:
            cells = [re.sub(r"\s+", " ", c.text).strip() for c in row.cells]
            if len(cells) < 4:
                continue

            group_cell = cells[0]
            if not GROUP_RE.search(group_cell):
                continue

            pair_cell = cells[1]
            original = cells[2]
            change_text = cells[3]
            room = cells[4] if len(cells) > 4 else ""

            pair_nums = extract_pair_numbers(pair_cell)
            if not pair_nums:
                continue

            entry = normalize_change_entry(original, change_text, room)
            for p in pair_nums:
                group_changes[p] = dict(entry)

    return group_changes, week_type, doc_date


def load_existing(path: str = CHANGES_FILE):
    if os.path.exists(path):
        try:
            with open(path, "r", encoding="utf-8") as f:
                data = json.load(f)
                return data if isinstance(data, dict) else {}
        except Exception as e:
            print(f"Не удалось прочитать {path}: {e}")
    return {}


def save_json_atomic(path: str, payload: dict):
    directory = os.path.dirname(os.path.abspath(path)) or "."
    fd, tmp_path = tempfile.mkstemp(prefix=".changes_", suffix=".tmp", dir=directory)
    try:
        with os.fdopen(fd, "w", encoding="utf-8") as f:
            json.dump(payload, f, ensure_ascii=False, indent=2)
            f.write("\n")
        os.replace(tmp_path, path)
    except Exception:
        try:
            os.unlink(tmp_path)
        except OSError:
            pass
        raise


def pick_week_anchor(week_overrides: dict, now_dt: datetime):
    if not week_overrides:
        return None
    max_allowed = (now_dt + timedelta(days=14)).strftime("%Y-%m-%d")
    valid_dates = sorted(
        (d for d in week_overrides.keys() if re.fullmatch(r"\d{4}-\d{2}-\d{2}", d) and d <= max_allowed),
        reverse=True,
    )
    if not valid_dates:
        valid_dates = sorted(week_overrides.keys(), reverse=True)
    latest_date = valid_dates[0]
    return {
        "date": latest_date,
        "type": week_overrides[latest_date],
        "source": "docx",
    }


def main():
    msk = timezone(timedelta(hours=3))
    now_dt = datetime.now(msk)
    now_str = now_dt.strftime("%d.%m.%Y %H:%M")
    default_year = now_dt.year
    recent_cutoff = (now_dt - timedelta(days=7)).strftime("%Y-%m-%d")

    existing = load_existing()
    changes = existing.get("changes", {}) if isinstance(existing.get("changes"), dict) else {}
    week_overrides = existing.get("week_overrides", {}) if isinstance(existing.get("week_overrides"), dict) else {}
    processed = set(existing.get("processed_dates", []))
    processed_urls = dict(existing.get("processed_urls", {})) if isinstance(existing.get("processed_urls"), dict) else {}

    session = requests.Session()
    session.headers.update(HEADERS)

    resp = session.get(PAGE_URL, timeout=25)
    resp.raise_for_status()
    main_html = normalize_html_response(resp)

    all_candidates = find_candidate_links(main_html, PAGE_URL, default_year)
    seen_candidate_urls = {u for _, u, _ in all_candidates}

    folders = find_month_folders(main_html, PAGE_URL)
    print(f"Найдено папок месяцев: {len(folders)} -> {[name for name, _ in folders]}")

    for folder_name, folder_url in folders:
        try:
            fr = session.get(folder_url, timeout=25)
            fr.raise_for_status()
            folder_html = normalize_html_response(fr)
            sub_candidates = find_candidate_links(folder_html, folder_url, default_year)
            for item in sub_candidates:
                if item[1] not in seen_candidate_urls:
                    seen_candidate_urls.add(item[1])
                    all_candidates.append(item)
        except Exception as e:
            print(f"Ошибка при открытии папки '{folder_name}' ({folder_url}): {e}")

    print(f"Всего найдено ссылок-кандидатов: {len(all_candidates)}")

    downloaded = 0
    for link_date, url, link_text in all_candidates:
        cached_date = link_date or processed_urls.get(url)
        if cached_date and cached_date < START_DATE:
            continue
        if cached_date and cached_date in processed and cached_date < recent_cutoff:
            continue

        try:
            r = session.get(url, timeout=25)
            r.raise_for_status()

            cd = r.headers.get("Content-Disposition", "")
            cd_date = extract_date(cd, default_year)

            day_changes, week_type, doc_date = parse_docx(r.content, default_year)
            if day_changes is None:
                continue

            final_date = link_date or cd_date or doc_date
            if not final_date:
                continue
            processed_urls[url] = final_date
            if final_date < START_DATE:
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

    week_anchor = pick_week_anchor(week_overrides, now_dt)

    output = {
        "updated_at": now_str,
        "week_anchor": week_anchor,
        "changes": dict(sorted(changes.items())),
        "week_overrides": dict(sorted(week_overrides.items())),
        "processed_dates": sorted(processed),
        "processed_urls": dict(sorted(processed_urls.items())),
    }

    save_json_atomic(CHANGES_FILE, output)

    print(
        f"Готово! Скачано .docx: {downloaded}, всего дат: {len(processed)}, "
        f"дней с заменами для {TARGET_GROUP}: {len(changes)}, неделя: {week_anchor}"
    )


if __name__ == "__main__":
    main()
