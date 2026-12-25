import io
import json
import os
import re
import tempfile
import time
from datetime import datetime, timedelta, timezone
from urllib.parse import unquote, urljoin, urlparse

import requests
import xlrd
from bs4 import BeautifulSoup
from docx import Document

PAGE_URL = "https://portal.novsu.ru/univer/timetable/spo/i.1473214//?id=1473211"
SPO_TIMETABLE_URL = "https://portal.novsu.ru/univer/timetable/spo/"
GROUP_XLS_FALLBACK = "https://portal.novsu.ru/npe/files/_timetable/ptk/6993.xls"
TARGET_GROUP = "6993"
START_DATE = "2026-09-01"
SEMESTER_START_MONDAY = "2026-08-31"
SEMESTER2_START = "2027-01-11"
DEFAULT_HOLIDAYS = [
    {
        "start": "2026-12-21",
        "end": "2027-01-10",
        "title": "Зимние каникулы",
        "sub": "с 21 декабря по 10 января — выход 11 января (экзамены 21 и 24 дек)",
        "iconKey": "snow",
    },
    {
        "start": "2027-07-01",
        "end": "2027-08-31",
        "title": "Летние каникулы",
        "sub": "Пар нет — можно отдыхать",
        "iconKey": "sun",
    },
]
CALENDAR_LINK_RE = re.compile(
    r"график|каникул|семестр|экзамен|аттестац|расписани|птк|6993|2027",
    re.IGNORECASE,
)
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
    """Определяет якорь верхней/нижней недели по консенсусу недель (устойчиво к опечаткам в шапке docx)."""
    if not week_overrides:
        return None
    max_allowed = (now_dt + timedelta(days=14)).strftime("%Y-%m-%d")
    valid = {
        d: v
        for d, v in week_overrides.items()
        if re.fullmatch(r"\d{4}-\d{2}-\d{2}", d) and d <= max_allowed and v in ("upper", "lower")
    }
    if not valid:
        return None

    # Если во 2-м семестре (>= 2027-01-11) уже накопилось 2+ дня с типом недели, доверяем новой фазе
    sem2 = {d: v for d, v in valid.items() if d >= SEMESTER2_START}
    pool = sem2 if len(sem2) >= 2 else valid

    by_week = {}
    for d, v in pool.items():
        dt = datetime.strptime(d, "%Y-%m-%d")
        mon = (dt - timedelta(days=dt.weekday())).strftime("%Y-%m-%d")
        by_week.setdefault(mon, {"upper": 0, "lower": 0})[v] += 1

    base_mon = datetime.strptime(SEMESTER_START_MONDAY, "%Y-%m-%d")
    phase_upper = 0
    phase_lower = 0
    anomalies = []

    for mon, counts in sorted(by_week.items()):
        maj = "upper" if counts["upper"] >= counts["lower"] else "lower"
        dt_mon = datetime.strptime(mon, "%Y-%m-%d")
        w_idx = (dt_mon - base_mon).days // 7
        if (w_idx % 2 == 0 and maj == "upper") or (w_idx % 2 == 1 and maj == "lower"):
            phase_upper += 1
        else:
            phase_lower += 1
        if counts["upper"] > 0 and counts["lower"] > 0:
            anomalies.append(mon)

    chosen = "upper" if phase_upper >= phase_lower else "lower"
    # Подсветим недели, которые целиком расходятся с итоговой фазой (копипаст-опечатки колледжа)
    for mon, counts in sorted(by_week.items()):
        maj = "upper" if counts["upper"] >= counts["lower"] else "lower"
        dt_mon = datetime.strptime(mon, "%Y-%m-%d")
        w_idx = (dt_mon - base_mon).days // 7
        expected = chosen if w_idx % 2 == 0 else ("lower" if chosen == "upper" else "upper")
        if maj != expected and mon not in anomalies:
            anomalies.append(mon)

    result = {
        "date": SEMESTER_START_MONDAY,
        "type": chosen,
        "source": "docx_consensus",
    }
    if anomalies:
        result["anomaly_weeks"] = sorted(anomalies)
    return result


def collect_calendar_links(session: requests.Session):
    """Собирает ссылки на расписание, календарный учебный график и 2-й семестр с портала НовГУ."""
    found = []
    seen = set()
    for page in (SPO_TIMETABLE_URL, PAGE_URL):
        try:
            r = session.get(page, timeout=20)
            r.raise_for_status()
            soup = BeautifulSoup(normalize_html_response(r), "html.parser")
            for a in soup.find_all("a", href=True):
                href = a["href"].strip()
                text = re.sub(r"\s+", " ", a.get_text(" ", strip=True))
                if not href or not text or href.startswith(("#", "javascript:", "mailto:", "tel:")):
                    continue
                if not CALENDAR_LINK_RE.search(text) and not CALENDAR_LINK_RE.search(href):
                    continue
                full_url = urljoin(page, href)
                if not is_novsu_url(full_url) or full_url in seen:
                    continue
                seen.add(full_url)
                found.append({"title": text[:120], "url": full_url})
                if len(found) >= 20:
                    return found
        except Exception as e:
            print(f"Не удалось проверить ссылки календаря на {page}: {e}")
    return found


DAY_NAME_TO_DOW = {
    "понедельник": "1",
    "вторник": "2",
    "среда": "3",
    "четверг": "4",
    "пятница": "5",
    "суббота": "6",
}

TIME_RANGE_RE = re.compile(r"(\d{1,2})[.:](\d{2})\s*[-–—]\s*(\d{1,2})[.:](\d{2})")
TEACHER_RE = re.compile(r"[А-ЯЁ][а-яё\-]+(?:\s+[А-ЯЁ]\.(?:\s*[А-ЯЁ]\.)?)")


def find_group_xls_url(calendar_links: list) -> str:
    for item in calendar_links:
        url = (item.get("url") or "").strip()
        if not url or not is_novsu_url(url):
            continue
        low = url.lower()
        if f"/{TARGET_GROUP}.xls" in low or f"/{TARGET_GROUP}.xlsx" in low:
            return url
    return GROUP_XLS_FALLBACK


def normalize_room(raw_room: str) -> str:
    r = re.sub(r"\s+", " ", (raw_room or "")).strip(" ,.;:")
    if not r:
        return ""
    if re.fullmatch(r"ауд\.?", r, re.IGNORECASE):
        return ""
    m = re.match(r"^ауд\.?\s*(.+)$", r, re.IGNORECASE)
    if m:
        val = m.group(1).strip(" ,.;:")
        return f"ауд. {val}" if val else ""
    if re.fullmatch(r"\d+[а-яА-Яa-zA-Z\-]*", r):
        return f"ауд. {r}"
    return r


def parse_single_lesson_text(raw: str):
    """Разбирает строку вида 'Математика, Ширина Т.С., ауд.410' или с п/г."""
    txt = re.sub(r"\s+", " ", (raw or "")).strip(" ,;")
    if not txt:
        return None

    # Убираем пустой хвост ', ауд.'
    txt = re.sub(r",?\s*ауд\.?\s*$", "", txt, flags=re.IGNORECASE).strip(" ,;")
    parts = [p.strip() for p in txt.split(",") if p.strip()]
    if not parts:
        return None

    subject = parts[0]
    subgroup = None
    teacher = ""
    room = ""

    for part in parts[1:]:
        if re.fullmatch(r"п/г\s*\d+", part, re.IGNORECASE):
            subgroup = re.sub(r"\s+", " ", part).lower()
            continue
        if re.search(r"ауд\.?", part, re.IGNORECASE) or re.search(r"зал|спорт|мастерск|лаб|онлайн|дистант", part, re.IGNORECASE) or re.fullmatch(r"\d+[а-яА-Яa-zA-Z\-]*", part):
            room = normalize_room(part)
            continue
        if not teacher and (TEACHER_RE.search(part) or re.search(r"^[А-ЯЁ][а-яё\-]+$", part)):
            teacher = part
            continue
        if not room:
            room = normalize_room(part)

    if subject:
        subject = subject[0].upper() + subject[1:]
    if subgroup and subgroup not in subject.lower():
        subject = f"{subject} ({subgroup})"

    return {
        "subject": subject,
        "teacher": teacher,
        "room": room,
    }


def parse_lesson_cell(raw: str):
    """Поддерживает обычные пары и пары с двумя подгруппами в одной ячейке."""
    txt = re.sub(r"\s+", " ", (raw or "")).strip()
    if not txt:
        return None

    # Если в ячейке указаны обе подгруппы ('п/г 1 ... п/г 2 ...')
    if re.search(r"п/г\s*1", txt, re.IGNORECASE) and re.search(r"п/г\s*2", txt, re.IGNORECASE):
        chunks = [c.strip(" ,;") for c in re.split(r",\s*(?=[^,]+,\s*п/г\s*[12])", txt, flags=re.IGNORECASE) if c.strip(" ,;")]
        if len(chunks) < 2:
            chunks = [c.strip(" ,;") for c in re.split(r",\s*(?=п/г\s*[12])", txt, flags=re.IGNORECASE) if c.strip(" ,;")]
        subgroups = []
        for ch in chunks:
            parsed = parse_single_lesson_text(ch)
            if parsed:
                subgroups.append(parsed)
        if len(subgroups) >= 2:
            base_subj = re.sub(r"\s*\(п/г\s*\d+\)\s*", "", subgroups[0]["subject"]).strip()
            teachers = " / ".join(s["teacher"] for s in subgroups if s["teacher"])
            rooms = " / ".join(s["room"] for s in subgroups if s["room"])
            return {
                "subject": base_subj,
                "teacher": teachers,
                "room": rooms,
                "subgroups": subgroups,
            }

    return parse_single_lesson_text(txt)


def parse_time_range(raw: str):
    m = TIME_RANGE_RE.search(raw or "")
    if not m:
        return None
    sh, sm, eh, em = (int(x) for x in m.groups())
    return {
        "start": f"{sh:02d}:{sm:02d}",
        "end": f"{eh:02d}:{em:02d}",
    }


def parse_group_xls(content: bytes, base_url: str, last_modified: str = None):
    if not content or content[:8] != b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1":
        return None

    wb = xlrd.open_workbook(file_contents=content, formatting_info=True)
    target_sheet = None
    for s_idx in range(wb.nsheets):
        sh = wb.sheet_by_index(s_idx)
        for rr in range(min(sh.nrows, 60)):
            if any(str(sh.cell_value(rr, cc)).strip().lower() == "понедельник" for cc in range(min(sh.ncols, 4))):
                target_sheet = sh
                break
        if target_sheet is not None:
            break
    if target_sheet is None:
        return None

    sh = target_sheet
    merged_by_top = {}
    covered = {}
    for rlo, rhi, clo, chi in sh.merged_cells:
        merged_by_top[(rlo, clo)] = (rhi - rlo, chi - clo)
        for rr in range(rlo, rhi):
            for cc in range(clo, chi):
                covered[(rr, cc)] = (rlo, clo)

    def cell_text(rr: int, cc: int) -> str:
        if rr < 0 or rr >= sh.nrows or cc < 0 or cc >= sh.ncols:
            return ""
        v = sh.cell_value(rr, cc)
        return re.sub(r"\s+", " ", str(v)).strip() if v not in ("", None) else ""

    # Заголовок и дата утверждения
    header_text = ""
    approved_date = None
    for rr in range(min(8, sh.nrows)):
        for cc in range(min(4, sh.ncols)):
            val = sh.cell_value(rr, cc)
            if isinstance(val, (int, float)) and sh.cell_type(rr, cc) in (xlrd.XL_CELL_DATE, xlrd.XL_CELL_NUMBER):
                if 44000 <= val <= 50000:
                    try:
                        y, m, d, *_ = xlrd.xldate_as_tuple(val, wb.datemode)
                        approved_date = f"{y:04d}-{m:02d}-{d:02d}"
                    except Exception:
                        pass
            elif isinstance(val, str):
                s = re.sub(r"\s+", " ", val).strip()
                if "семестр" in s.lower() or "учебный год" in s.lower():
                    header_text = s

    # Находим границы дней недели по колонке 0
    day_starts = []
    for rr in range(sh.nrows):
        low = cell_text(rr, 0).lower()
        if low in DAY_NAME_TO_DOW:
            rowspan = merged_by_top.get((rr, 0), (1, 1))[0]
            day_starts.append((DAY_NAME_TO_DOW[low], rr, rr + max(rowspan, 1)))

    if not day_starts:
        return None

    # Всегда идём до начала следующего дня недели (в xls объединение колонки дня иногда обрывается раньше конца дня!)
    day_ranges = []
    for i, (dow, start_r, _end_r) in enumerate(day_starts):
        next_start = day_starts[i + 1][1] if i + 1 < len(day_starts) else sh.nrows
        day_ranges.append((dow, start_r, next_start))

    base_schedule = {}
    pairs_time = {}
    lessons_count = 0

    for dow, r_start, r_end in day_ranges:
        day_obj = {}
        pair_idx = 0
        rr = r_start
        while rr < r_end:
            time_raw = cell_text(rr, 1)
            tr = parse_time_range(time_raw)
            if not tr:
                rr += 1
                continue

            pair_idx += 1
            p_key = str(pair_idx)
            pairs_time.setdefault(p_key, tr)
            slot_span = merged_by_top.get((rr, 1), (1, 1))[0]
            if slot_span < 1:
                slot_span = 1

            if slot_span >= 2:
                # Проверяем, объединена ли ячейка предмета (both) или разделена (upper/lower)
                top_span = merged_by_top.get((rr, 2), (1, 1))[0]
                if top_span >= 2:
                    entry = parse_lesson_cell(cell_text(rr, 2))
                    day_obj[p_key] = {"both": entry} if entry else None
                    if entry:
                        lessons_count += 1
                else:
                    up_entry = parse_lesson_cell(cell_text(rr, 2))
                    lo_entry = parse_lesson_cell(cell_text(rr + 1, 2))
                    if up_entry or lo_entry:
                        slot = {}
                        if up_entry:
                            slot["upper"] = up_entry
                            lessons_count += 1
                        if lo_entry:
                            slot["lower"] = lo_entry
                            lessons_count += 1
                        day_obj[p_key] = slot
                    else:
                        day_obj[p_key] = None
            else:
                entry = parse_lesson_cell(cell_text(rr, 2))
                day_obj[p_key] = {"both": entry} if entry else None
                if entry:
                    lessons_count += 1

            rr += slot_span

        base_schedule[dow] = day_obj

    if lessons_count == 0:
        return None

    return {
        "base_schedule": base_schedule,
        "pairs_time": dict(sorted(pairs_time.items(), key=lambda kv: int(kv[0]))),
        "meta": {
            "url": base_url,
            "last_modified": last_modified,
            "approved_date": approved_date,
            "header": header_text,
            "lessons_count": lessons_count,
        },
    }


def fetch_group_xls_schedule(session: requests.Session, xls_url: str):
    """Скачивает и парсит актуальное базовое расписание 6993.xls с портала НовГУ."""
    parsed = urlparse(xls_url)
    base_url = f"{parsed.scheme}://{parsed.netloc}{parsed.path}"
    fresh_url = f"{base_url}?rnd={int(time.time())}"
    try:
        r = session.get(fresh_url, timeout=25, headers={"Cache-Control": "no-cache"})
        r.raise_for_status()
        res = parse_group_xls(r.content, base_url, r.headers.get("Last-Modified"))
        if not res:
            print(f"[XLS] Не удалось распарсить {fresh_url}")
            return None
        print(
            f"[XLS] OK: {base_url} | lm={res['meta']['last_modified']} | "
            f"approved={res['meta']['approved_date']} | пар={res['meta']['lessons_count']} | "
            f"header={res['meta']['header']!r}"
        )
        return res
    except Exception as e:
        print(f"[XLS] Ошибка при загрузке {fresh_url}: {e}")
        return None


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
    calendar_links = collect_calendar_links(session) or existing.get("calendar_links", [])
    xls_url = find_group_xls_url(calendar_links)
    xls_parsed = fetch_group_xls_schedule(session, xls_url)

    output = {
        "updated_at": now_str,
        "week_anchor": week_anchor,
        "holidays": existing.get("holidays") or DEFAULT_HOLIDAYS,
        "calendar_links": calendar_links,
        "base_schedule": xls_parsed["base_schedule"] if xls_parsed else existing.get("base_schedule"),
        "pairs_time": xls_parsed["pairs_time"] if xls_parsed else existing.get("pairs_time"),
        "base_schedule_meta": xls_parsed["meta"] if xls_parsed else existing.get("base_schedule_meta"),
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
