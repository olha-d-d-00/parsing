import os
import re
import sys
import textract
import datetime as dt
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path
from typing import Dict, Any, Optional

import pandas as pd
from pypdf import PdfReader
from docx import Document as DocxDocument
import olefile
from PIL import Image
from zoneinfo import ZoneInfo

# === Google Drive API ===
import ast
import tempfile
import mimetypes
from googleapiclient.discovery import build
from googleapiclient.http import MediaIoBaseDownload
from google.oauth2.credentials import Credentials
from google_auth_oauthlib.flow import InstalledAppFlow
from google.auth.transport.requests import Request


# ==== helpers for header parsing & cleaning ====

HEADER_KEYS = ("From", "To", "Cc", "Bcc", "Subject")

# Заголовок вида "From: ..." / "To: ..." / ...
HEADER_WITH_COLON = re.compile(r"^(From|To|Cc|Bcc|Subject)\s*:\s*(.*)$", re.IGNORECASE)

# Любой следующий заголовок/разделитель "шапки", на которых мы останавливаем сбор многострочного значения:
HEADER_STOP = re.compile(
    r"^(From|To|Cc|Bcc|Subject|Sent|Date|Time|Attachments?|Attachment|De|Para|Objet|От|Кому|Тема|Копия|Скрытая\s+копия)\s*:",
    re.IGNORECASE
)

# Лояльная форма без двоеточия: "From ..." / "To ..." / ...
HEADER_LAX = re.compile(r"^(From|To|Cc|Bcc)\s+(.*)$", re.IGNORECASE)

# --- НОВЫЕ ПАТТЕРНЫ ДЛЯ БЛОЧНОГО ПАРСИНГА ВНУТРИ ЛЮБОЙ СТРОКИ ---

SUBJECT_LINE = re.compile(r"^\s*Subject\s*:\s*(.+)$", re.IGNORECASE)


# Список «стоп-ярлыков» (на них мы останавливаем значение) — расширяемый
HEADER_LABELS = r"(From|To|Cc|Bcc|Subject)"
HEADER_STOPS  = r"(From|To|Cc|Bcc|Subject|Sent|Date|Time|Attachments?|Attachment|De|Para|Objet|От|Кому|Тема|Копия|Скрытая\s+копия)"

# Единый блок: ищем Label[:]? <value> ДО следующего ярлыка/стопа ИЛИ конца текста
# ВАЖНО: (?s) включает новый строк, \b не требует начала строки — найдём заголовок в середине строки
HEADER_BLOCK_ANYLINE = re.compile(
    rf"(?is)\b(?P<label>{HEADER_LABELS})\s*(?P<colon>:)?\s*(?P<val>.+?)(?=\b{HEADER_STOPS}\s*:|\Z)"
)

# Вырезание «подписей»/мусора внутри значения (если внезапно попали в блок)
NOISE_CUT = re.compile(
    r"(?is)\b(Sent\s+from\s+my\s+BlackBerry.*?$|Machine\s+Translated\s+by\s+Google.*?$)"
)

# --- email only (строки с '@') ---
EMAIL_RE = re.compile(r"[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}")

EMAIL_HEADER_MODE = "strict"


def _maybe_prepend_to_path(p: Path):
    try:
        if p and p.exists():
            os.environ["PATH"] = str(p) + os.pathsep + os.environ.get("PATH", "")
    except Exception:
        pass

# 1) ENV var: set EXTRA_PATHS="/opt/poppler/bin;/usr/local/bin" (use ; or :)
_extra = os.environ.get("EXTRA_PATHS", "")
if _extra:
    # Используем родной разделитель для ОС: ';' на Windows, ':' на POSIX
    for chunk in _extra.split(os.pathsep):
        if chunk.strip():
            _maybe_prepend_to_path(Path(chunk.strip()))

# 2) ./bin рядом со скриптом (если есть)
try:
    _script_dir = Path(__file__).resolve().parent
    _maybe_prepend_to_path(_script_dir / "bin")
except Exception:
    pass



# === XMP helpers ===
def _parse_xmp_creation_app(xmp_data) -> Optional[str]:
    """Вернёт название приложения из XMP: xmp:CreatorTool или tiff:Software."""
    try:
        if isinstance(xmp_data, bytes):
            xmp_str = xmp_data.decode("utf-8", errors="ignore")
        else:
            xmp_str = str(xmp_data)
        root = ET.fromstring(xmp_str)
        ns = {
            "x":   "adobe:ns:meta/",
            "rdf": "http://www.w3.org/1999/02/22-rdf-syntax-ns#",
            "xmp": "http://ns.adobe.com/xap/1.0/",
            "tiff":"http://ns.adobe.com/tiff/1.0/",
        }
        n = root.find(".//xmp:CreatorTool", ns)
        if n is not None and n.text and n.text.strip():
            return n.text.strip()
        n = root.find(".//tiff:Software", ns)
        if n is not None and n.text and n.text.strip():
            return n.text.strip()
    except Exception:
        pass
    return None


def _find_emails(text: str) -> list[str]:
    """Вернёт уникальные e-mail (порядок сохранится)."""
    if not text:
        return []
    raw = EMAIL_RE.findall(text)
    # подчистим обрамления и отделители
    cleaned = [e.strip(" <>;,()\"'") for e in raw if "@" in e]
    seen = set()
    out = []
    for e in cleaned:
        k = e.casefold()
        if k not in seen:
            seen.add(k)
            out.append(e)
    return out

def _join_emails(emails: list[str]) -> Optional[str]:
    emails = _dedup(emails)          # убрать дубли
    return ";\n".join(emails) if emails else None


# OAuth scopes: читаем метаданные, ревизии и содержимое (read-only)
GDRIVE_SCOPES = [
    "https://www.googleapis.com/auth/drive.readonly",
    "https://www.googleapis.com/auth/drive.metadata.readonly",
]

# --- cross-platform safe filename for Windows/macOS/Linux ---
def _safe_name(name: str) -> str:
    # заменяем запрещённые в Windows символы + управляющие переводы строк
    name = re.sub(r'[\\/:*?"<>|\r\n]+', '_', name)
    # убираем завершающие точки и пробелы (Windows такое не любит)
    name = name.rstrip(' .')
    # на всякий случай, если имя опустело
    return name or 'file'


def _normalize_newlines(text: str) -> str:
    return text.replace("\r\n", "\n").replace("\r", "\n")

def _is_service_trash(val: str) -> bool:
    v = (val or "").strip().lower()
    trash_tokens = (
        "python-docx", "unknown", "microsoft office user", "document generator",
        "ms word", "word", "libreoffice", "writer", "system", "user"
    )
    return any(t in v for t in trash_tokens)

def _clean_value(v: str) -> str:
    if not v:
        return v
    v = re.sub(r"^\s*mailto\s*:\s*", "", v, flags=re.IGNORECASE)
    v = v.strip().strip("[]").strip("<>").strip('\'"').strip()
    v = re.sub(r"\s+", " ", v)  # схлопнем множественные пробелы
    return v

def _dedup(values) -> list[str]:
    seen, out = set(), []
    for x in values:
        x = _clean_value(x)
        if not x:
            continue
        if x not in seen:
            seen.add(x)
            out.append(x)
    return out

def _dedup_join(values) -> Optional[str]:
    out = _dedup(values)
    return "; ".join(out) if out else None

def _dedup_join_newline(values) -> Optional[str]:
    out = _dedup(values)
    return ";\n".join(out) if out else None


def _parse_headers_from_text(text: str) -> dict:
    """
    STRICT: по всему документу собираем e-mail/Subject ТОЛЬКО из валидных «шапок»
    (From/To/Cc/Bcc/Subject с переносами). Подписи и тело игнорируем.
    LEGACY: старое поведение (для отладки).
    """
    out = {
        "subjects": [],
        "from": None, "to": None, "cc": None, "bcc": None,
        "author_text": None,
        "last_modified_by_text": None,
    }
    if not text:
        return out

    if EMAIL_HEADER_MODE == "legacy":
        # ---- твоя прежняя логика (без изменений) ----
        t = _normalize_newlines(text).replace("\xa0", " ")
        subjects = []
        for raw in t.split("\n"):
            line = raw.strip()
            msub = SUBJECT_LINE.match(line)
            if msub:
                val = _clean_value(msub.group(1))
                if val:
                    subjects.append(val)
        from_vals, to_vals, cc_vals, bcc_vals = [], [], [], []
        for m in HEADER_BLOCK_ANYLINE.finditer(t):
            label = m.group("label").title()
            if label == "Subject":
                continue
            colon = (m.group("colon") is not None)
            val   = (m.group("val") or "").strip()
            nc = NOISE_CUT.search(val)
            if nc:
                val = val[:nc.start()].rstrip()
            val = _clean_value(val)
            if not val:
                continue
            if label in ("From","To","Cc","Bcc") and not colon:
                if not re.search(r"@|mailto\s*:", val, flags=re.IGNORECASE):
                    continue
            emails = _find_emails(val)
            if not emails:
                continue
            if label == "From": from_vals.extend(emails)
            elif label == "To": to_vals.extend(emails)
            elif label == "Cc": cc_vals.extend(emails)
            elif label == "Bcc": bcc_vals.extend(emails)
        out["subjects"] = _dedup(subjects)
        out["from"] = _join_emails(from_vals)
        out["to"]   = _join_emails(to_vals)
        out["cc"]   = _join_emails(cc_vals)
        out["bcc"]  = _join_emails(bcc_vals)
        return out

    # ---- STRICT режим ----
    t = _normalize_newlines(text).replace("\xa0", " ")
    lines = t.split("\n")

    MAX_BLOCK_SPAN = 60   # максимум строк в одной «шапке»
    MAX_GAP_LINES  = 1    # допускаем 0–1 пустую строку внутри «шапки»

    agg_subjects, agg_from, agg_to, agg_cc, agg_bcc = [], [], [], [], []

    def _match_header_line(s: str):
        m = HEADER_WITH_COLON.match(s)
        if m:
            return m.group(1).title(), True, (m.group(2) or "").strip()
        m2 = HEADER_LAX.match(s)
        if m2:
            val = (m2.group(2) or "").strip()
            if re.search(r"@|mailto\s*:", val, flags=re.IGNORECASE):
                return m2.group(1).title(), False, val
        return None, None, None

    i, n = 0, len(lines)
    while i < n:
        line = lines[i].rstrip()
        label, has_colon, val = _match_header_line(line)
        if not label:
            i += 1
            continue

        block_start = i
        gap_left = MAX_GAP_LINES

        cur_subject = None
        cur_from, cur_to, cur_cc, cur_bcc = [], [], [], []
        current_label = label
        current_val_parts = [val] if val else []

        def _flush_field():
            nonlocal current_label, current_val_parts, cur_subject, cur_from, cur_to, cur_cc, cur_bcc
            if not current_label:
                current_val_parts = []
                return
            raw_val = " ".join(p.strip() for p in current_val_parts if p is not None).strip()
            if not raw_val:
                current_label = None
                current_val_parts = []
                return
            m_noise = NOISE_CUT.search(raw_val)
            if m_noise:
                raw_val = raw_val[:m_noise.start()].rstrip()
            val_clean = _clean_value(raw_val)
            if current_label == "Subject":
                if val_clean and not cur_subject:
                    cur_subject = val_clean
            elif current_label in ("From","To","Cc","Bcc"):
                emails = _find_emails(val_clean)
                if emails:
                    if current_label == "From": cur_from.extend(emails)
                    elif current_label == "To": cur_to.extend(emails)
                    elif current_label == "Cc": cur_cc.extend(emails)
                    elif current_label == "Bcc": cur_bcc.extend(emails)
            current_label = None
            current_val_parts = []

        j = i + 1
        while j < n and (j - block_start) <= MAX_BLOCK_SPAN:
            s = lines[j].rstrip()

            if current_label and (s.startswith(" ") or s.startswith("\t")):
                current_val_parts.append(s.strip())
                j += 1
                continue

            lbl2, has_colon2, val2 = _match_header_line(s)
            if lbl2:
                _flush_field()
                current_label = lbl2
                current_val_parts = [val2] if val2 else []
                j += 1
                continue

            if s.strip() == "":
                if gap_left > 0:
                    gap_left -= 1
                    j += 1
                    continue
                else:
                    break
            else:
                break

        _flush_field()

        # блок валиден, если есть хотя бы один адрес или Subject
        if cur_subject or cur_from or cur_to or cur_cc or cur_bcc:
            if cur_subject and cur_subject not in agg_subjects:
                agg_subjects.append(cur_subject)
            agg_from.extend(cur_from)
            agg_to.extend(cur_to)
            agg_cc.extend(cur_cc)
            agg_bcc.extend(cur_bcc)

        i = max(j, i + 1)

    out["subjects"] = _dedup(agg_subjects)
    out["from"] = _join_emails(agg_from)
    out["to"]   = _join_emails(agg_to)
    out["cc"]   = _join_emails(agg_cc)
    out["bcc"]  = _join_emails(agg_bcc)
    return out


# ---------- настройки ----------
SUPPORTED = {".pdf", ".docx", ".doc", ".png", ".jpg", ".jpeg"}

# формат для вывода дат
OUT_DATE_FMT = "%Y-%m-%d %H:%M:%S"

# Целевая тайм-зона для "aware" дат
OUT_TZ = ZoneInfo(os.environ.get("OUT_TZ", "Europe/London"))

def _make_out_path(label: str) -> Path:
    """
    Имя: DD.MM.YYYY_HH.MM_metadata_{label}.xlsx
    Время берём в зоне Europe/London (учитывает BST/GMT автоматически).
    """
    now_uk = dt.datetime.now(ZoneInfo("Europe/London"))
    ts = now_uk.strftime("%d.%m.%Y_%H.%M")  # точка между часами и минутами
    base = _safe_name(label) or "file"
    filename = f"{ts}_metadata_{base}.xlsx"
    return Path.cwd() / filename

def _as_text(v) -> Optional[str]:
    """Нормализация строковых значений: bytes -> utf-8 (fallback cp1251), str -> strip; None -> None"""
    if v is None:
        return None
    if isinstance(v, bytes):
        try:
            v = v.decode("utf-8", errors="strict")
        except Exception:
            v = v.decode("cp1251", errors="ignore")
    v = str(v)
    # убрать случайные обрамляющие кавычки вида b'..' если кто-то уже str(bytes) сделал раньше
    if len(v) >= 3 and v.startswith("b'") and v.endswith("'"):
        v = v[2:-1]
    if len(v) >= 4 and v.startswith('b"') and v.endswith('"'):
        v = v[2:-1]
    return v.strip()


_CANON_MAP = {
    "jpeg": "jpg", "jpe": "jpg",
    "tif": "tiff",
    "htm": "html",
}

_B_LITERAL = re.compile(r"^b(['\"]).*\1$", re.DOTALL)

MIME_TO_EXT = {
    "application/pdf": "pdf",
    "application/msword": "doc",
    "application/vnd.openxmlformats-officedocument.wordprocessingml.document": "docx",
    "application/vnd.ms-powerpoint": "ppt",
    "application/vnd.openxmlformats-officedocument.presentationml.presentation": "pptx",
    "application/vnd.ms-excel": "xls",
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet": "xlsx",
    "image/png": "png",
    "image/jpeg": "jpg",
}

def _is_reasonable_ext(ext: Optional[str]) -> bool:
    if not ext:
        return False
    # допускаем короткие алфанумерические расширения 1–5 символов
    return re.fullmatch(r"[A-Za-z0-9]{1,5}", ext) is not None

def _ext_from_name(name: str) -> Optional[str]:
    # НЕ доверяем Path.suffix без проверки, потому что в имени есть даты с точками
    cand = Path(name).suffix.lstrip(".").lower()
    if _is_reasonable_ext(cand):
        return _canonical_ext(cand)
    return None

def _ext_from_gdrive(file_obj: dict) -> Optional[str]:
    # 1) Явное fileExtension от Drive
    ext = (file_obj.get("fileExtension") or "").strip().lower()
    ext = _canonical_ext(ext) if ext else None
    if ext:
        return ext
    # 2) Маппинг по mimeType
    mime = (file_obj.get("mimeType") or "").lower()
    ext = MIME_TO_EXT.get(mime)
    if ext:
        return ext
    # 3) Осторожно с именем
    return _ext_from_name(file_obj.get("name", "") or "")


def _ext_from_mime(mime: Optional[str]) -> Optional[str]:
    """Вернёт расширение (без точки) по MIME-типа, с явным маппингом и fallback на mimetypes."""
    if not mime:
        return None
    mime = mime.lower().strip()
    mapping = {
        "application/pdf": "pdf",
        "application/msword": "doc",
        "application/vnd.openxmlformats-officedocument.wordprocessingml.document": "docx",
        "application/vnd.ms-powerpoint": "ppt",
        "application/vnd.openxmlformats-officedocument.presentationml.presentation": "pptx",
        "application/vnd.ms-excel": "xls",
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet": "xlsx",
        "image/png": "png",
        "image/jpeg": "jpg",
        "image/tiff": "tiff",
        "text/plain": "txt",
        "text/html": "html",
        "application/rtf": "rtf",
    }
    ext = mapping.get(mime)
    if ext:
        return ext
    try:
        guess = mimetypes.guess_extension(mime)
        if guess:
            return guess.lstrip(".")
    except Exception:
        pass
    return None

def _doc_type_from_mime(mime: Optional[str]) -> Optional[str]:
    ext = _ext_from_mime(mime)
    return ext.upper() if ext else None

def _final_text(v) -> Optional[str]:
    # None/NaN как есть
    if v is None:
        return None
    # Если это реально bytes — декодируем
    if isinstance(v, (bytes, bytearray)):
        try:
            v = v.decode("utf-8")
        except Exception:
            v = v.decode("cp1251", errors="ignore")
        return _clean_value(v)

    s = str(v)

    # Если это строка-«представление байтов» вида b'...' или b"..."
    if _B_LITERAL.match(s):
        try:
            parsed = ast.literal_eval(s)  # попытаемся получить bytes
            if isinstance(parsed, (bytes, bytearray)):
                try:
                    s = parsed.decode("utf-8")
                except Exception:
                    s = parsed.decode("cp1251", errors="ignore")
            else:
                # на всякий: просто снимем обёртку b''/b""
                s = s[2:-1] if (s.startswith("b'") and s.endswith("'")) else (s[2:-1] if (s.startswith('b"') and s.endswith('"')) else s)
        except Exception:
            # fallback: снять префикс b''/b""
            s = s[2:-1] if (s.startswith("b'") and s.endswith("'")) else (s[2:-1] if (s.startswith('b"') and s.endswith('"')) else s)

    return _clean_value(s)

def _canonical_ext(ext_no_dot: str) -> Optional[str]:
    if not ext_no_dot:
        return None
    e = ext_no_dot.lower()
    e = _CANON_MAP.get(e, e)
    return e

def _doc_type_from_ext(ext: str) -> str:
    """ext — с точкой. Document Type = КАНОНИЧЕСКОЕ РАСШИРЕНИЕ в UPPERCASE (JPG, PDF, DOCX...)."""
    base = (ext or "").lstrip(".")
    canon = _canonical_ext(base)
    return canon.upper() if canon else "FILE"

def _to_london_or_same(dt_obj: Optional[dt.datetime]) -> Optional[dt.datetime]:
    """Если aware -> перевести в Europe/London; если naive -> вернуть как есть; None -> None."""
    if not dt_obj:
        return None
    if dt_obj.tzinfo:
        return dt_obj.astimezone(OUT_TZ).replace(tzinfo=None)  # далее форматируем без TZ
    return dt_obj

def _fmt_dt(dt_obj: Optional[dt.datetime], source_tag: Optional[str]) -> tuple[Optional[str], Optional[str]]:
    """
    Вернёт (display_value, note).
    aware -> конвертируем в Europe/London и форматируем без пометки.
    naive -> форматируем как есть + ' (no TZ; source: ...)'
    """
    if not dt_obj:
        return None, None
    if dt_obj.tzinfo:
        v = _to_london_or_same(dt_obj)
        return v.replace(microsecond=0).strftime(OUT_DATE_FMT), None
    # naive:
    v = dt_obj.replace(microsecond=0).strftime(OUT_DATE_FMT)
    note = f" (no TZ; source: {source_tag})" if source_tag else " (no TZ)"
    return v, note

def _put_date(meta: Dict[str, Any], key: str, dt_obj: Optional[dt.datetime], source_tag: str):
    """Установить meta[key] и meta[key+'__note'] по правилам форматирования."""
    val, note = _fmt_dt(dt_obj, source_tag)
    if val:
        meta[key] = val
        if note:
            meta[key + "__note"] = note

def _min_date_pick(val_a: Optional[str], note_a: Optional[str],
                   val_b: Optional[str], note_b: Optional[str]) -> tuple[Optional[str], Optional[str]]:
    """Выбрать более раннюю по строковым значениям (формат OUT_DATE_FMT), вернуть (val, note)."""
    def _p(s):
        try:
            return dt.datetime.strptime(s, OUT_DATE_FMT) if s else None
        except Exception:
            return None
    da, db = _p(val_a), _p(val_b)
    if da and db:
        return (val_a, note_a) if da <= db else (val_b, note_b)
    return (val_a or val_b, note_a if val_a else note_b)


# ---------- утилиты дат ----------
def _to_str(dt_obj: Optional[dt.datetime]) -> Optional[str]:
    if not dt_obj:
        return None
    if dt_obj.tzinfo:
        dt_obj = dt_obj.astimezone(dt.timezone.utc).replace(tzinfo=None)
    return dt_obj.replace(microsecond=0).strftime(OUT_DATE_FMT)

def _from_str(s: Optional[str]) -> Optional[dt.datetime]:
    if not s:
        return None
    try:
        return dt.datetime.strptime(s, OUT_DATE_FMT)
    except Exception:
        return None

def _prefer_earliest_date(a: Optional[str], b: Optional[str]) -> Optional[str]:
    """Вернёт более раннюю дату (в формате OUT_DATE_FMT)."""
    da, db = _from_str(a), _from_str(b)
    if da and db:
        return _to_str(min(da, db))
    return a or b


def _parse_pdf_date(s: Optional[str]) -> Optional[dt.datetime]:
    if not s:
        return None
    s = str(s).strip()

    # 1) убрать D:
    if s.startswith("D:"):
        s = s[2:].strip()

    # 2) нормализовать +02'00' -> +0200
    s = re.sub(r"([+\-]\d{2})'?(\d{2})'?", r"\1\2", s)

    # 3) поддержать ISO-подобные строки: 2024-07-24T10:20:30Z / +02:00
    if "T" in s or "-" in s:
        iso = s.replace("Z", "+00:00")
        # поправить смещение +0200 -> +02:00
        m = re.match(r"^(.*[+\-]\d{2}):?(\d{2})$", iso)
        if m:
            iso = m.group(1) + ":" + m.group(2)
        try:
            return dt.datetime.fromisoformat(iso)
        except Exception:
            pass

    # 4) классические форматы PDF
    for fmt in ("%Y%m%d%H%M%S%z", "%Y%m%d%H%M%S", "%Y%m%d%H%M%z", "%Y%m%d%H%M", "%Y%m%d"):
        try:
            return dt.datetime.strptime(s, fmt)
        except Exception:
            continue

    return None



def _file_times(path: Path) -> Dict[str, Optional[str]]:
    st = path.stat()
    created = dt.datetime.fromtimestamp(getattr(st, "st_ctime", st.st_mtime))
    modified = dt.datetime.fromtimestamp(st.st_mtime)

    mod_val, mod_note = _fmt_dt(modified, "FS st_mtime")
    crt_val, crt_note = _fmt_dt(created, "FS st_ctime")

    return {
        "Date of Last Modification": mod_val,
        "Date of Last Modification__note": mod_note,
        "Date of Creation (internal)": crt_val,      # внутренний ключ
        "Date of Creation (internal)__note": crt_note,
    }


def _extract_email_headers_from_text(text: str) -> Dict[str, Optional[str]]:
    p = _parse_headers_from_text(text)
    return {
        "Email Subject": _dedup_join_newline(p.get("subjects", [])),
        "Email From": p.get("from"),
        "Email To": p.get("to"),
        "Email CC": p.get("cc"),
        "Email BCC": p.get("bcc"),
        "_Author_text": p.get("author_text"),
        "_LastModifiedBy_text": p.get("last_modified_by_text"),
    }

# ---------- извлечение метаданных ----------
def extract_pdf(path: Path) -> Dict[str, Any]:
    meta = {
        "Author": None,
        "Date of Last Save": None,
        "Name of the Last Person to Edit": None,
        "Name of the Last Person to Modify": None,
        "Name of the Last Person to Save": None,
        "Document Date": None,
        "Email Subject": None,
        "Email From": None,
        "Email To": None,
        "Email CC": None,
        "Email BCC": None,
        "Creation App": None,
    }
    try:
        r = PdfReader(str(path))
        info = r.metadata or {}

        # --- Info-метаданные (/Author, /Subject, /CreationDate, /ModDate) ---
        author = getattr(info, "author", None) or info.get("/Author")
        subj   = getattr(info, "subject", None) or info.get("/Subject")
        c      = getattr(info, "creation_date", None) or info.get("/CreationDate")
        m      = getattr(info, "mod_date", None)      or info.get("/ModDate")
        cdt    = _parse_pdf_date(str(c)) if c else None
        mdt    = _parse_pdf_date(str(m)) if m else None

        meta["Author"] = _as_text(author) if author and not _is_service_trash(str(author)) else None
        s = _as_text(subj)
        meta["Email Subject"] = _clean_value(s) if s else None

        # === XMP-метаданные (часто тут корректные даты) ======================
        xmp_create_dt = None
        xmp_modify_dt = None
        try:
            xmp = getattr(r, "xmp_metadata", None)
        except Exception:
            xmp = None

        if xmp:
            # пытаемся найти дату создания
            for attr in ("xmp_createDate", "createDate", "CreateDate", "xmp:CreateDate"):
                v = getattr(xmp, attr, None)
                if v:
                    xmp_create_dt = _parse_pdf_date(str(v))
                    if xmp_create_dt:
                        break
            # и дату изменения / последнего сохранения
            for attr in ("xmp_modifyDate", "modifyDate", "metadataDate",
                         "xmp_metadataDate", "xmp:ModifyDate", "xmp:MetadataDate"):
                v = getattr(xmp, attr, None)
                if v:
                    xmp_modify_dt = _parse_pdf_date(str(v))
                    if xmp_modify_dt:
                        break

        # --- App/Tool, где создан PDF ---
        creator_app = None

        # 1) XMP CreatorTool — самый точный источник
        try:
            xmp = getattr(r, "xmp_metadata", None)
        except Exception:
            xmp = None

        if xmp:
            for attr in ("xmp_creatorTool", "creatorTool", "CreatorTool", "xmp:CreatorTool"):
                v = getattr(xmp, attr, None)
                if v:
                    creator_app = str(v).strip()
                    break

        # 2) PDF Info: /Creator, затем /Producer (как fallback)
        if not creator_app:
            creator_app = (
                    (info.get("/Creator") or getattr(info, "creator", None)) or
                    (info.get("/Producer") or getattr(info, "producer", None))
            )

        if creator_app:
            meta["Creation App"] = _clean_value(str(creator_app))

        # --- Выбор дат с учётом TZ и пометок источника ---
        # Document Date = минимум из Info.Create и XMP.Create
        c_val, c_note = _fmt_dt(cdt, "PDF Info /CreationDate")
        x_val, x_note = _fmt_dt(xmp_create_dt, "PDF XMP CreateDate")
        dd_val, dd_note = _min_date_pick(c_val, c_note, x_val, x_note)
        if dd_val:
            meta["Document Date"] = dd_val
            if dd_note:
                meta["Document Date__note"] = dd_note

        # Date of Last Save: XMP.Modify приоритетнее, иначе Info.ModDate
        if xmp_modify_dt or mdt:
            v, note = _fmt_dt(xmp_modify_dt or mdt, "PDF XMP ModifyDate" if xmp_modify_dt else "PDF Info /ModDate")
            if v:
                meta["Date of Last Save"] = v
                if note:
                    meta["Date of Last Save__note"] = note


        # --- Дальше всё как у вас: читаем первые страницы и парсим заголовки ---
        try:
            pages_to_read = min(5, len(r.pages))
            text_lines = []
            for i in range(pages_to_read):
                page_txt = r.pages[i].extract_text() or ""
                text_lines.append(page_txt)
            text = "\n".join(text_lines)
            headers = _extract_email_headers_from_text(text)

            if not meta["Email Subject"] and headers.get("Email Subject"):
                meta["Email Subject"] = headers["Email Subject"]

            for k in ("Email From", "Email To", "Email CC", "Email BCC"):
                val = headers.get(k)
                if val:
                    meta[k] = val

            if not meta["Author"]:
                at = headers.get("_Author_text")
                if at:
                    meta["Author"] = at

            lmb = headers.get("_LastModifiedBy_text")
            if lmb:
                # В PDF специальных полей нет — если нашли в тексте, подставим во все три
                for key in ("Name of the Last Person to Edit",
                            "Name of the Last Person to Modify",
                            "Name of the Last Person to Save"):
                    if not meta[key] or _is_service_trash(str(meta[key])):
                        meta[key] = lmb
        except Exception:
            pass

    except Exception:
        pass
    return meta



def extract_docx(path: Path) -> Dict[str, Any]:
    meta = {
        "Author": None,
        "Date of Last Save": None,
        "Name of the Last Person to Edit": None,
        "Name of the Last Person to Modify": None,
        "Name of the Last Person to Save": None,
        "Document Date": None,
        "Email Subject": None,
        "Email From": None,
        "Email To": None,
        "Email CC": None,
        "Email BCC": None,
        "Creation App": None,
    }
    try:
        d = DocxDocument(str(path))
        cp = d.core_properties
        _put_date(meta, "Document Date",
                  cp.created if isinstance(cp.created, dt.datetime) else None,
                  "DOCX core:created")
        _put_date(meta, "Date of Last Save",
                  cp.modified if isinstance(cp.modified, dt.datetime) else None,
                  "DOCX core:modified")
        author = cp.author or None
        meta["Author"] = author if author and not _is_service_trash(str(author)) else None
        last_by = cp.last_modified_by or None
        if last_by and not _is_service_trash(str(last_by)):
            meta["Name of the Last Person to Edit"] = last_by
            meta["Name of the Last Person to Modify"] = last_by
            meta["Name of the Last Person to Save"] = last_by

        if getattr(cp, "subject", None):
            meta["Email Subject"] = cp.subject

        # custom properties (вдруг автор/адреса прописаны там)
        props = _read_docx_custom_props(path)  # ключи в lower()
        def pick(*keys):
            for k in keys:
                if k in props and props[k]:
                    return props[k]
            return None
        meta["Email Subject"] = meta["Email Subject"] or pick("subject", "email subject", "emailsubject")
        meta["Email From"]    = pick("from", "emailfrom", "email from", "sender", "from address", "fromaddr") or meta["Email From"]
        meta["Email To"]      = pick("to", "emailto", "email to", "recipient", "to address", "toaddr") or meta["Email To"]
        meta["Email CC"]      = pick("cc", "emailcc", "email cc") or meta["Email CC"]
        meta["Email BCC"]     = pick("bcc", "emailbcc", "email bcc") or meta["Email BCC"]

        app_name = _read_docx_app_name(path)   # функция-помощник, которую мы добавляли
        if app_name:
            meta["Creation App"] = app_name

        # оставляем только адреса с '@' (если кастомные свойства/текст вернули что-то ещё)
        for key in ("Email From", "Email To", "Email CC", "Email BCC"):
            meta[key] = _join_emails(_find_emails(meta.get(key) or ""))

        # разбор видимого текста
        need_body_scan = not (meta["Email Subject"] and (meta["Email From"] or meta["Email To"] or meta["Email CC"] or meta["Email BCC"]))
        if need_body_scan:
            parts = []
            for p in d.paragraphs:
                if p.text:
                    parts.append(p.text)
            for t in d.tables:
                for row in t.rows:
                    for cell in row.cells:
                        if cell.text:
                            parts.append(cell.text)
            text = "\n".join(parts)
            headers = _extract_email_headers_from_text(text)

            if not meta["Email Subject"] and headers.get("Email Subject"):
                meta["Email Subject"] = headers["Email Subject"]

            for k in ("Email From", "Email To", "Email CC", "Email BCC"):
                val = headers.get(k)
                if val and not meta[k]:
                    meta[k] = val

            if not meta["Author"]:
                at = headers.get("_Author_text")
                if at:
                    meta["Author"] = at

            lmb = headers.get("_LastModifiedBy_text")
            if lmb:
                for key in ("Name of the Last Person to Edit",
                            "Name of the Last Person to Modify",
                            "Name of the Last Person to Save"):
                    if not meta[key] or _is_service_trash(str(meta[key])):
                        meta[key] = lmb

    except Exception:
        pass
    return meta


def extract_doc(path: Path) -> Dict[str, Any]:
    meta = {
        "Author": None,
        "Date of Last Save": None,
        "Name of the Last Person to Edit": None,
        "Name of the Last Person to Modify": None,
        "Name of the Last Person to Save": None,
        "Document Date": None,
        "Email Subject": None,
        "Email From": None,
        "Email To": None,
        "Email CC": None,
        "Email BCC": None,
        "Creation App": None,
    }
    try:
        if olefile.isOleFile(str(path)):
            with olefile.OleFileIO(str(path)) as ole:
                md = ole.get_metadata()
                # Даты из OLE с пометками источника
                _put_date(meta, "Document Date", getattr(md, "create_time", None), "DOC OLE create_time")
                _put_date(meta, "Date of Last Save", getattr(md, "last_saved_time", None), "DOC OLE last_saved_time")
                creating_app = (
                        getattr(md, "creating_application", None) or
                        getattr(md, "creating_app", None) or
                        getattr(md, "application", None)
                )
                if creating_app:
                    meta["Creation App"] = _as_text(creating_app)
                author = _as_text(getattr(md, "author", None))
                meta["Author"] = author if author and not _is_service_trash(author) else None

                subj = getattr(md, "subject", None)
                if subj:
                    meta["Email Subject"] = _as_text(subj)

                last_saved_by = getattr(md, "last_saved_by", None)
                if last_saved_by and not _is_service_trash(str(last_saved_by)):
                    meta["Name of the Last Person to Save"] = last_saved_by
                    # Нет отдельных полей Edit/Modify — используем то же значение как наиболее близкое
                    meta["Name of the Last Person to Edit"] = meta["Name of the Last Person to Edit"] or last_saved_by
                    meta["Name of the Last Person to Modify"] = meta["Name of the Last Person to Modify"] or last_saved_by



                subj = getattr(md, "subject", None)
                if subj:
                    meta["Email Subject"] = subj

        # дополнительно: разбор текста документа (для email-заголовков/маркеров)
        text = extract_doc_text(path)
        if text:
            headers = _extract_email_headers_from_text(text)

            if not meta["Email Subject"] and headers.get("Email Subject"):
                meta["Email Subject"] = headers["Email Subject"]

            for k in ("Email From", "Email To", "Email CC", "Email BCC"):
                val = headers.get(k)
                if val:
                    meta[k] = val

            if not meta["Author"]:
                at = headers.get("_Author_text")
                if at:
                    meta["Author"] = at

            lmb = headers.get("_LastModifiedBy_text")
            if lmb:
                for key in ("Name of the Last Person to Edit",
                            "Name of the Last Person to Modify",
                            "Name of the Last Person to Save"):
                    if not meta[key] or _is_service_trash(str(meta[key])):
                        meta[key] = lmb

    except Exception:
        pass
    return meta

def extract_doc_text(path: Path) -> str:
    try:
        text = textract.process(str(path))
        return text.decode("utf-8", errors="ignore")
    except Exception:
        return ""


def extract_png(path: Path) -> Dict[str, Any]:
    meta = {
        "Author": None,
        "Date of Last Save": None,
        "Name of the Last Person to Edit": None,
        "Name of the Last Person to Modify": None,
        "Name of the Last Person to Save": None,
        "Document Date": None,
        "Email Subject": None,
        "Email From": None,
        "Email To": None,
        "Email CC": None,
        "Email BCC": None,
        "Creation App": None,
    }
    try:
        with Image.open(str(path)) as im:
            info = im.info

            # 1) Прямые текстовые поля PNG
            author = info.get("Author") or info.get("Creator") or info.get("artist")
            meta["Author"] = _as_text(author) if author and not _is_service_trash(str(author)) else None

            subj = info.get("Title") or info.get("Description")
            s = _as_text(subj)
            meta["Email Subject"] = _clean_value(s) if s else None

            sw = (info.get("Software") or info.get("software") or
                  info.get("Creator") or info.get("Application") or
                  info.get("Creator Tool"))
            if sw:
                meta["Creation App"] = _as_text(sw) or None

            # 2) XMP (если нет Software)
            if not meta["Creation App"]:
                xmp_blob = info.get("XML:com.adobe.xmp") or info.get("xmp") or info.get("XMP")
                if xmp_blob:
                    app = _parse_xmp_creation_app(xmp_blob)
                    if app:
                        meta["Creation App"] = app

            # 3) (редко) EXIF: 0x0131 = Software  ← ИСПРАВЛЕНО: через _as_text
            if not meta["Creation App"] and hasattr(im, "getexif"):
                try:
                    exif = im.getexif()
                    if exif:
                        sw = exif.get(305)
                        if sw:
                            meta["Creation App"] = _as_text(sw) or None
                except Exception:
                    pass

            # 4) Почтовые поля (нормализация + дедуп)
            if "From" in info:
                v = _as_text(info["From"])
                meta["Email From"] = _join_emails(_find_emails(v))
            if "To" in info:
                v = _as_text(info["To"])
                meta["Email To"] = _join_emails(_find_emails(v))
            if "CC" in info:
                v = _as_text(info["CC"])
                meta["Email CC"] = _join_emails(_find_emails(v))
            if "BCC" in info:
                v = _as_text(info["BCC"])
                meta["Email BCC"] = _join_emails(_find_emails(v))

            # 5) Creation Time -> Document Date  ← УЖЕ ПРАВИЛЬНО
            ct = info.get("Creation Time") or info.get("creation_time")
            dt_obj = None
            if isinstance(ct, str):
                for f in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d", "%d.%m.%Y %H:%M:%S"):
                    try:
                        dt_obj = dt.datetime.strptime(ct, f)
                        break
                    except Exception:
                        continue
            _put_date(meta, "Document Date", dt_obj, "PNG Creation Time")

    except Exception:
        pass
    return meta



def extract_for_file(path: Path, fs_fallback: bool = True) -> Dict[str, Any]:
    ext = path.suffix.lower()
    canon_ext = _canonical_ext(ext.lstrip(".")) or (ext.lstrip(".") or None)
    base = {
        "Document Date": None,
        "Document Type": _doc_type_from_ext(ext),
        "Creation App": None,
        "File Extension": canon_ext,
        "Email Subject": None,
        "Filename": path.name,
        "Author": None,
        "Email From": None,
        "Email To": None,
        "Email CC": None,
        "Email BCC": None,
        "Date of Last Save": None,
        "Date of Last Modification": None,
        "Name of the Last Person to Edit": None,
        "Name of the Last Person to Modify": None,
        "Name of the Last Person to Save": None,
    }
    specific = {}
    try:
        if ext == ".pdf":
            specific = extract_pdf(path)
        elif ext == ".docx":
            specific = extract_docx(path)
        elif ext == ".doc":
            specific = extract_doc(path)
        elif ext == ".png":
            specific = extract_png(path)
        elif ext in {".jpg", ".jpeg"}:
            specific = extract_png(path)  # для JPG берём ту же логику, что и PNG
    except Exception:
        pass

    # --- ЛОГИКА ДАТ ---
    if fs_fallback:
        # используем FS-метки только как подстраховку
        times = _file_times(path)

        # подстраховка Document Date (минимум из метадаты и FS create)
        d1, n1 = specific.get("Document Date"), specific.get("Document Date__note")
        d2, n2 = times.get("Date of Creation (internal)"), times.get("Date of Creation (internal)__note")
        dd, nn = _min_date_pick(d1, n1, d2, n2)
        if dd:
            specific["Document Date"] = dd
            if nn:
                specific["Document Date__note"] = nn

        # если нет Date of Last Save — ставим из FS Last Modification
        if not specific.get("Date of Last Save"):
            specific["Date of Last Save"] = times.get("Date of Last Modification")
            if times.get("Date of Last Modification__note"):
                specific["Date of Last Save__note"] = times.get("Date of Last Modification__note")

        base.update(specific)
        base.update({
            "Date of Last Modification": times["Date of Last Modification"],
        })
        if times.get("Date of Last Modification__note"):
            base["Date of Last Modification__note"] = times.get("Date of Last Modification__note")
        return base

    # fs_fallback == False → Drive-режим: НИКАКИХ FS-дат
    base.update(specific)
    return base

def _merge_rows(pre: Dict[str, Any], post: Dict[str, Any]) -> Dict[str, Any]:
    """
    pre — из Google Drive (мета/ревизии),
    post — из содержимого файла.
    """
    def pick(a, b):
        # предпочитаем b, если оно осмысленное
        return b if (b and str(b).strip()) else a

    out = dict(pre)

    # Контент: тема и автор — берём из post, если есть
    for k in ("Email Subject", "Author"):
        out[k] = pick(out.get(k), post.get(k))

    # Почтовые поля: гарантированно только адреса (на случай, если где-то вернулся мусор)
    for k in ("Email From", "Email To", "Email CC", "Email BCC"):
        post_clean = post.get(k) or None  # доверяем только уже распарсенному по шапкам
        out[k] = pick(out.get(k), post_clean)

    # Даты: Document Date — оставляем как минимум из (pre, post) с учётом примечаний
    dd_val, dd_note = _min_date_pick(
        out.get("Document Date"), out.get("Document Date__note"),
        post.get("Document Date"), post.get("Document Date__note"),
    )
    out["Document Date"] = dd_val
    if dd_note:
        out["Document Date__note"] = dd_note

    # Для Last Save / Last Modification не берём post-значение, если оно помечено как FS
    def pick_date(pre_key: str):
        pre_val  = out.get(pre_key)
        pre_note = out.get(pre_key + "__note")
        post_val  = post.get(pre_key)
        post_note = post.get(pre_key + "__note")
        is_fs = isinstance(post_note, str) and "FS" in post_note  # <- фильтр FS
        return (post_val if (post_val and not is_fs) else pre_val), (post_note if (post_val and not is_fs) else pre_note)

    for k in ("Date of Last Save", "Date of Last Modification"):
        v, note = pick_date(k)
        if v:
            out[k] = v
            if note:
                out[k + "__note"] = note

    # Тип/расширение/приложение создания
    for k in ("Document Type", "File Extension", "Creation App"):
        out[k] = pick(out.get(k), post.get(k))

    # ФИО последних действий
    for k in ("Name of the Last Person to Edit",
              "Name of the Last Person to Modify",
              "Name of the Last Person to Save"):
        cand = post.get(k)
        if cand and not _is_service_trash(str(cand)):
            out[k] = cand

    return out


def walk_folder(folder: Path):
    for p in folder.rglob("*"):
        if p.is_file() and p.suffix.lower() in SUPPORTED:
            yield p

def gdrive_get_service(credentials_json: str = "credentials.json", token_json: str = "token.json"):
    """
    Интерактивная авторизация OAuth (локально один раз).
    Сначала ищем creds/token рядом со скриптом, потом по переданным путям/текущей директории.
    В headless окружении fallback на run_console().
    """
    # 1) Разрешаем пути: абсолютный -> как есть; относительный -> пробуем рядом со скриптом
    def _resolve_maybe_local(name: str) -> Path:
        p = Path(name)
        if p.is_absolute() and p.exists():
            return p
        try:
            base = Path(__file__).resolve().parent
            cand = base / name
            if cand.exists():
                return cand
        except Exception:
            pass
        return Path(name)

    credentials_json = str(_resolve_maybe_local(credentials_json))
    token_json = str(_resolve_maybe_local(token_json))

    creds = None
    if os.path.exists(token_json):
        creds = Credentials.from_authorized_user_file(token_json, GDRIVE_SCOPES)

    if not creds or not creds.valid:
        if creds and creds.expired and creds.refresh_token:
            creds.refresh(Request())
        else:
            flow = InstalledAppFlow.from_client_secrets_file(credentials_json, GDRIVE_SCOPES)
            try:
                creds = flow.run_local_server(port=0)
            except Exception:
                creds = flow.run_local_server(port=0, open_browser=False)
        with open(token_json, "w", encoding="utf-8") as f:
            f.write(creds.to_json())

    return build("drive", "v3", credentials=creds)



def gdrive_list_files(service, folder_id: str):
    q = (
        f"'{folder_id}' in parents and trashed=false "
        f"and mimeType != 'application/vnd.google-apps.folder'"
    )
    fields = (
        "nextPageToken, files("
        "id,name,mimeType,fileExtension,createdTime,modifiedTime,"
        "owners(displayName,emailAddress),"
        "lastModifyingUser(displayName,emailAddress)"
        ")"
    )
    page_token = None
    while True:
        res = service.files().list(
            q=q,
            fields=fields,
            pageToken=page_token,
            pageSize=1000,
            includeItemsFromAllDrives=True,
            supportsAllDrives=True,
        ).execute()
        for f in res.get("files", []):
            yield f
        page_token = res.get("nextPageToken")
        if not page_token:
            break


def gdrive_latest_revision_user(service, file_id: str) -> Optional[str]:
    """
    Берём последнюю ревизию и её lastModifyingUser (если есть).
    Работает и для 'google-apps' файлов, и для двоичных.
    """
    try:
        fields = "revisions(id,modifiedTime,lastModifyingUser(displayName,emailAddress))"
        res = service.revisions().list(fileId=file_id, fields=fields, pageSize=200).execute()
        revs = res.get("revisions", [])
        if not revs:
            return None
        revs = sorted(revs, key=lambda r: r.get("modifiedTime", ""), reverse=True)
        last = revs[0]
        u = last.get("lastModifyingUser") or {}
        # Пытаемся отдать ФИО с email
        dn = (u.get("displayName") or "").strip()
        em = (u.get("emailAddress") or "").strip()
        if dn and em:
            return f"{dn} <{em}>"
        return dn or em or None
    except Exception:
        return None

def gdrive_earliest_revision_time(service, file_id: str) -> Optional[dt.datetime]:
    """Возвращает самую раннюю доступную дату по ревизиям файла в Google Drive."""
    try:
        fields = "revisions(modifiedTime)"
        res = service.revisions().list(
            fileId=file_id,
            fields=fields,
            pageSize=200,
        ).execute()
        times = []
        for r in res.get("revisions", []):
            mt = r.get("modifiedTime")
            if mt:
                times.append(dt.datetime.fromisoformat(mt.replace("Z", "+00:00")))
        return min(times) if times else None
    except Exception:
        return None


def gdrive_export_or_download(service, file_obj: dict, tmp_dir: str) -> Optional[Path]:
    """
    Для Google-файлов — export в поддерживаемый формат; для двоичных — прямой download.
    Возвращает путь к локальному временному файлу или None.
    """
    file_id = file_obj["id"]
    raw_name = file_obj.get("name") or file_id
    name = _safe_name(raw_name)  # <<< вот это добавили
    mime = file_obj.get("mimeType", "")
    dst = None

    try:
        if mime.startswith("application/vnd.google-apps."):
            # Маппинг экспорта в наши поддерживаемые форматы
            export_map = {
                "application/vnd.google-apps.document":  "application/vnd.openxmlformats-officedocument.wordprocessingml.document",  # DOCX
                "application/vnd.google-apps.presentation": "application/pdf",  # PDF
                "application/vnd.google-apps.spreadsheet":  "application/pdf",  # PDF (чтобы парсер мог хотя бы текст прочесть)
                "application/vnd.google-apps.drawing":      "application/pdf",
            }
            out_mime = export_map.get(mime)
            if not out_mime:
                return None

            # расширение по mime
            ext = ".docx" if out_mime.endswith("wordprocessingml.document") else ".pdf"
            dst = Path(tmp_dir) / f"{name}{ext}"

            req = service.files().export_media(fileId=file_id, mimeType=out_mime)
            with open(dst, "wb") as fh:
                downloader = MediaIoBaseDownload(fh, req)
                done = False
                while not done:
                    _, done = downloader.next_chunk()
            return dst

        else:
            # Обычный файл — скачиваем как есть
            # Расширение берём надёжно: fileExtension -> mimeType -> разумный суффикс имени
            ext = _ext_from_gdrive(file_obj)
            suffix = f".{ext}" if ext else ""
            dst = Path(tmp_dir) / f"{name}{suffix}"

            req = service.files().get_media(fileId=file_id)
            with open(dst, "wb") as fh:
                downloader = MediaIoBaseDownload(fh, req)
                done = False
                while not done:
                    _, done = downloader.next_chunk()
            return dst
    except Exception:
        return None


def gdrive_meta_to_row(file_obj: dict, rev_user: Optional[str], rev_first_dt: Optional[dt.datetime] = None) -> Dict[str, Any]:
    owners = file_obj.get("owners", []) or []
    owner_dn = (owners[0].get("displayName") if owners else None) or None

    last_mod_user = file_obj.get("lastModifyingUser") or {}
    last_dn = (last_mod_user.get("displayName") or "").strip()
    last_em = (last_mod_user.get("emailAddress") or "").strip()
    last_user = f"{last_dn} <{last_em}>" if last_dn and last_em else (last_dn or last_em or None)

    # Для старых колонок мы по-прежнему используем last_person (ревизии → потом fallback на lastModifyingUser)
    last_person = rev_user or last_user or owner_dn

    # --- Тип/расширение как и раньше ---
    mime = (file_obj.get("mimeType") or "").strip().lower()
    if mime.startswith("application/vnd.google-apps."):
        if mime.endswith(".document"):
            file_ext = "docx"
            doc_type = "DOCX"
        else:
            file_ext = "pdf"
            doc_type = "PDF"
    else:
        ext = _ext_from_gdrive(file_obj)
        file_ext = ext or ""
        doc_type = ext.upper() if ext else (_doc_type_from_mime(mime) or "FILE")

    # --- Даты из Drive ---
    created_dt = dt.datetime.fromisoformat(file_obj["createdTime"].replace("Z", "+00:00")) if file_obj.get("createdTime") else None
    mod_dt     = dt.datetime.fromisoformat(file_obj["modifiedTime"].replace("Z", "+00:00")) if file_obj.get("modifiedTime") else None

    # Форматируем с пометками источника
    created_val, created_note = _fmt_dt(created_dt, "Drive createdTime")
    modified_val, modified_note = _fmt_dt(mod_dt, "Drive modifiedTime")

    # Для старой колонки "Document Date" у тебя был выбор минимума из created и earliest revision:
    earliest_dt = created_dt
    if rev_first_dt and (earliest_dt is None or rev_first_dt < earliest_dt):
        earliest_dt = rev_first_dt
    dd_val, dd_note = _fmt_dt(earliest_dt, "Drive earliest revision" if (rev_first_dt and earliest_dt == rev_first_dt) else "Drive createdTime")

    row = {
        "Date of Created on Drive": created_val,
        "Date of Created on Drive__note": created_note,
        "Date of Modify on Drive": modified_val,
        "Date of Modify on Drive__note": modified_note,
        "Name of the Last Person to Modify on Drive": last_user,
        "Document Date": dd_val,
        "Document Date__note": dd_note,
        "Document Type": doc_type,
        "Creation App": None,
        "File Extension": file_ext,
        "Email Subject": None,
        "Filename": file_obj.get("name"),
        "Author": owner_dn,
        "Email From": None, "Email To": None, "Email CC": None, "Email BCC": None,
        "Date of Last Save": modified_val,
        "Date of Last Save__note": modified_note,
        "Date of Last Modification": modified_val,
        "Date of Last Modification__note": modified_note,
        "Name of the Last Person to Edit":   last_person,
        "Name of the Last Person to Modify": last_person,
        "Name of the Last Person to Save":   last_person,
    }
    return row

def _gdrv_list(service, q: str, fields_inside: str):
    """Генератор для files().list с постраничной выборкой."""
    page_token = None
    full_fields = f"nextPageToken, files({fields_inside})"
    while True:
        res = service.files().list(
            q=q,
            fields=full_fields,
            pageToken=page_token,
            pageSize=1000,
            includeItemsFromAllDrives=True,
            supportsAllDrives=True,
        ).execute()
        for f in res.get("files", []):
            yield f
        page_token = res.get("nextPageToken")
        if not page_token:
            break

def gdrive_walk_files_recursive(service, root_folder_ids: list[str]):
    """
    Обходит ВСЕ вложенные папки любой глубины, отдаёт только файлы (не папки).
    """
    from collections import deque
    queue = deque(root_folder_ids)
    seen_folders = set()
    file_fields = (
        "id,name,mimeType,fileExtension,createdTime,modifiedTime,"
        "owners(displayName,emailAddress),"
        "lastModifyingUser(displayName,emailAddress)"
    )
    while queue:
        folder_id = queue.popleft()
        if folder_id in seen_folders:
            continue
        seen_folders.add(folder_id)

        # 1) Файлы в этой папке
        q_files = (
            f"'{folder_id}' in parents and trashed=false "
            f"and mimeType != 'application/vnd.google-apps.folder'"
        )
        for f in _gdrv_list(service, q_files, file_fields):
            yield f

        # 2) Вложенные папки — добавляем в очередь
        q_folders = (
            f"'{folder_id}' in parents and trashed=false "
            f"and mimeType = 'application/vnd.google-apps.folder'"
        )
        for sub in _gdrv_list(service, q_folders, "id,name"):
            sub_id = sub.get("id")
            if sub_id and sub_id not in seen_folders:
                queue.append(sub_id)



def main():
    if len(sys.argv) < 2:
        print("Usage:")
        print("  Local:  python collect_metadata.py <local_folder_path> [output.xlsx]")
        print("  Drive:  python collect_metadata.py --drive-folder <FOLDER_ID[,FOLDER_ID2,...]> [output.xlsx] [credentials.json] [token.json]")
        sys.exit(1)

    drive_mode = (sys.argv[1] == "--drive-folder")
    rows = []

    if drive_mode:
        # ----- Google Drive режим: несколько ID, рекурсивно -----
        # out_xlsx и список ID
        raw_ids = sys.argv[2]
        folder_ids = [s.strip() for s in raw_ids.split(",") if s.strip()]
        if not folder_ids:
            print("[ERROR] --drive-folder: no valid folder IDs")
            sys.exit(2)

        # креды
        creds_json = sys.argv[4] if len(sys.argv) >= 5 else "credentials.json"
        token_json = sys.argv[5] if len(sys.argv) >= 6 else "token.json"
        service = gdrive_get_service(credentials_json=creds_json, token_json=token_json)

        # Имя выходного файла: если задан явным аргументом — уважаем его,
        # иначе формируем по правилу из имени папки(папок) Drive.
        if len(sys.argv) >= 4:
            out_xlsx = _make_out_path(sys.argv[3])
        else:
            def _get_folder_name(fid: str) -> str:
                try:
                    meta = service.files().get(fileId=fid, fields="name").execute()
                    return meta.get("name") or fid
                except Exception:
                    return fid

            if len(folder_ids) == 1:
                out_xlsx = _make_out_path(_get_folder_name(folder_ids[0]))
            else:
                first = _get_folder_name(folder_ids[0])
                out_xlsx = _make_out_path(f"{first}_plus{len(folder_ids) - 1}")

        for fid in folder_ids:
            print(f"[DEBUG] Root folder: https://drive.google.com/drive/folders/{fid}")

        with tempfile.TemporaryDirectory() as tmpdir:
            count = 0
            seen_ids = set()

            # Рекурсивно обходим ВСЕ вложенные папки во всех корневых ID
            for fobj in gdrive_walk_files_recursive(service, folder_ids):
                try:
                    fid = fobj.get("id")
                    if not fid or fid in seen_ids:
                        continue
                    seen_ids.add(fid)

                    # 1) Метаданные/ревизии из Drive
                    rev_user = gdrive_latest_revision_user(service, fid)
                    rev_first_dt = gdrive_earliest_revision_time(service, fid)
                    pre = gdrive_meta_to_row(fobj, rev_user, rev_first_dt)

                    # 2) Скачивание/экспорт во временный файл + парсинг содержимого
                    local_path = gdrive_export_or_download(service, fobj, tmpdir)
                    post = {}
                    if local_path and local_path.exists():
                        try:
                            post = extract_for_file(local_path, fs_fallback=False)
                            # вернуть оригинальное имя
                            post["Filename"] = fobj.get("name") or post.get("Filename")
                        except Exception as e:
                            print(f"[WARN] extract_for_file failed for {fobj.get('name')}: {e}")

                    # 3) Слияние “Drive + файл”
                    row = _merge_rows(pre, post)
                    rows.append(row)

                    count += 1
                    if count % 50 == 0:
                        print(f"[DEBUG] Processed {count} files from Drive...")
                except Exception as e:
                    print(f"[WARN] Failed on Drive file {fobj.get('name')} ({fobj.get('id')}): {e}")

    else:
        # ----- Локальный режим -----
        out_xlsx = _make_out_path(sys.argv[2]) if len(sys.argv) >= 3 else _make_out_path(Path(sys.argv[1]).expanduser().resolve().name)

        folder = Path(sys.argv[1]).expanduser().resolve()
        files = list(walk_folder(folder))
        print(f"[DEBUG] Scan folder: {folder}")
        print(f"[DEBUG] Found files: {len(files)}")
        for p in files[:10]:
            print(f"[DEBUG] {p}")
        if not files:
            print("[ERROR] Нет ни одного .pdf/.doc/.docx/.png/.jpg/.jpeg в указанной папке (с учётом подпапок).")
            sys.exit(2)

        for p in files:
            try:
                row = extract_for_file(p)
                rows.append(row)
            except Exception as e:
                print(f"[WARN] Failed on {p}: {e}")

    # ----- Экспорт в Excel -----
    columns = [
        "Document Date", "Document Type", "Creation App", "File Extension", "Email Subject", "Filename", "Author",
        "Email From", "Email To", "Email CC", "Email BCC", "Date of Created on Drive", "Date of Modify on Drive",
        "Name of the Last Person to Modify on Drive", "Date of Last Save", "Date of Last Modification",
        "Name of the Last Person to Edit", "Name of the Last Person to Modify", "Name of the Last Person to Save",
    ]
    df = pd.DataFrame(rows, columns=columns)
    # Глобальная чистка b'' и байтов
    for col in df.columns:
        df[col] = df[col].map(_final_text)

    # слить пометки __note в ячейки с датами
    for col in ["Document Date", "Date of Last Save", "Date of Last Modification",
                "Date of Created on Drive", "Date of Modify on Drive"]:
        note_col = col + "__note"
        notes = pd.Series([(r.get(note_col) if isinstance(r, dict) else None) for r in rows], dtype="object")
        base_vals = df[col].fillna("")
        note_vals = notes.fillna("")
        df[col] = (base_vals + note_vals).replace("", pd.NA)

    # переносы строк в «текстовых» полях
    if "Email Subject" in df.columns:
        df["Email Subject"] = df["Email Subject"].apply(
            lambda s: s.replace("; ", ";\n") if isinstance(s, str) else s
        )
    for col in ["Email From", "Email To", "Email CC", "Email BCC"]:
        if col in df.columns:
            df[col] = df[col].apply(
                lambda s: s.replace("; ", ";\n") if isinstance(s, str) else s
            )

    with pd.ExcelWriter(out_xlsx, engine="xlsxwriter") as writer:
        sheet_name = "Sheet1"
        df.to_excel(writer, index=False, sheet_name=sheet_name)
        wb = writer.book
        ws = writer.sheets[sheet_name]

        # === Форматы ===
        wrap_fmt = wb.add_format({"text_wrap": True, "valign": "top"})
        header_fmt = wb.add_format({
            "text_wrap": True,
            "valign": "vcenter",
            "align": "center",
            "bold": True
        })
        email_wrap_fmt = wb.add_format({"text_wrap": True, "valign": "top"})

        headers = list(df.columns)
        email_cols = ["Email From", "Email To", "Email CC"]
        has_bcc = ("Email BCC" in df.columns)  # <<< ДОБАВИТЬ: объявляем единожды

        # 1) НЕ email столбцы: ширина = len(header) + 3 см (≈ 15.5 «символов Excel»)
        EXTRA_CHARS_FOR_3CM = 15.5
        for col_idx, col_name in enumerate(headers):
            if col_name not in email_cols and col_name != "Email BCC":  # ← чтобы не задвоить установку ширины BCC
                header_chars = len(str(col_name))
                width = min(120.0, float(header_chars) + float(EXTRA_CHARS_FOR_3CM))
                ws.set_column(int(col_idx), int(col_idx), float(width), wrap_fmt)

        # ←← ДОБАВИТЬ ЭТО СРАЗУ ПОСЛЕ ЦИКЛА:
        if has_bcc:
            bcc_idx = headers.index("Email BCC")
            bcc_header_chars = len("Email BCC")
            bcc_default_width = min(120.0, float(bcc_header_chars) + float(EXTRA_CHARS_FOR_3CM))
            ws.set_column(int(bcc_idx), int(bcc_idx), float(bcc_default_width), wrap_fmt)
        # 2) Email-столбцы: ширина по самому длинному e-mail (как раньше)
        def _max_line_len(series: pd.Series) -> int:
            m = 0
            for v in series.fillna(""):
                for line in str(v).splitlines():
                    if len(line) > m:
                        m = len(line)
            return m

        for col in email_cols:
            if col in df.columns:
                idx = headers.index(col)
                col_width = _max_line_len(df[col])
                col_width = min(100, col_width + 6)  # небольшой запас
                ws.set_column(int(idx), int(idx), float(col_width), email_wrap_fmt)

        # ←← ДОБАВИТЬ ЭТО СРАЗУ ПОСЛЕ ЦИКЛА:
        if has_bcc:
            # Проверяем, есть ли адреса (грубая проверка '@')
            has_bcc_emails = any(("@" in str(v)) for v in df["Email BCC"].dropna())
            if has_bcc_emails:
                bcc_idx = headers.index("Email BCC")
                bcc_width = _max_line_len(df["Email BCC"])
                bcc_width = min(100, bcc_width + 6)
                ws.set_column(int(bcc_idx), int(bcc_idx), float(bcc_width), email_wrap_fmt)

        # 3) Заголовок: центр по горизонтали/вертикали + wrap
        ws.set_row(int(0), None, header_fmt)

        # 4) Высота строк: по максимуму строк среди Email Subject + всех email-колонок
        base_height = 15.0  # pt
        height_cols = ["Email Subject"] + [c for c in email_cols if c in df.columns]
        if has_bcc:
            has_bcc_emails = any(("@" in str(v)) for v in df["Email BCC"].dropna())
            if has_bcc_emails:
                height_cols.append("Email BCC")
        for r in range(len(df)):
            max_lines = 1
            for c in height_cols:
                if c in df.columns:
                    val = "" if pd.isna(df.at[r, c]) else str(df.at[r, c])
                    lines = max(1, val.count("\n") + 1)
                    if lines > max_lines:
                        max_lines = lines
            ws.set_row(int(r + 1), float(base_height) * float(max_lines))


    print(f"Done. Files processed: {len(df)}")
    print(f"Saved to: {out_xlsx}")


def _read_docx_custom_props(path: Path) -> Dict[str, str]:
    """
    Возвращает словарь custom properties из DOCX (docProps/custom.xml).
    Ключи — имена свойств (без учёта регистра), значения — строки.
    Если файла нет — возвращает {}.
    """
    props: Dict[str, str] = {}
    try:
        with zipfile.ZipFile(str(path), "r") as zf:
            if "docProps/custom.xml" not in zf.namelist():
                return props
            xml_bytes = zf.read("docProps/custom.xml")
        root = ET.fromstring(xml_bytes)
        for prop in root:
            name = prop.attrib.get("name") or prop.attrib.get("{http://schemas.openxmlformats.org/officeDocument/2006/custom-properties}name")
            if not name:
                continue
            name_lc = name.strip().lower()
            val = None
            for child in prop:
                if child.text and child.text.strip():
                    val = child.text.strip()
                    break
            if val:
                props[name_lc] = val
    except Exception:
        pass
    return props

def _read_docx_app_name(path: Path) -> Optional[str]:
    """
    Возвращает название приложения из DOCX (docProps/app.xml -> <Application>).
    """
    try:
        with zipfile.ZipFile(str(path), "r") as zf:
            if "docProps/app.xml" not in zf.namelist():
                return None
            xml_bytes = zf.read("docProps/app.xml")
        root = ET.fromstring(xml_bytes)
        ns = {"ep": "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"}
        node = root.find("ep:Application", ns)
        if node is not None and node.text:
            return node.text.strip()
    except Exception:
        pass
    return None

if __name__ == "__main__":
    main()