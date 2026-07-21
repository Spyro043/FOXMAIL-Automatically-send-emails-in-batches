import csv
import ctypes
import ctypes.wintypes
import base64
from email.message import EmailMessage
from email.utils import formataddr, make_msgid
import html
import mimetypes
import os
import re
import smtplib
import ssl
import sys
import threading
import time
import urllib.parse
import urllib.request
import webbrowser
import zipfile
from string import Formatter
from tkinter import BOTH, END, LEFT, RIGHT, X, Button, Canvas, Entry, Frame, Label, Listbox, StringVar, Text, Tk, colorchooser, filedialog, font, messagebox, ttk
from xml.etree import ElementTree as ET


EMAIL_RE = re.compile(r"^[A-Z0-9._%+\-]+@[A-Z0-9.\-]+\.[A-Z]{2,}$", re.I)
HEADER_NAME_HINTS = ("姓名", "名字", "客户", "联系人", "称呼", "name", "customer", "client", "contact")
HEADER_EMAIL_HINTS = ("邮箱", "邮件", "email", "e-mail", "mail")
GENERIC_MAILBOX_NAMES = {
    "admin",
    "business",
    "contact",
    "cs",
    "customer",
    "enquiry",
    "enquiries",
    "hello",
    "help",
    "hr",
    "info",
    "inquiry",
    "mail",
    "marketing",
    "office",
    "order",
    "orders",
    "postmaster",
    "production",
    "procurement",
    "purchase",
    "purchasing",
    "sales",
    "service",
    "support",
    "team",
}
FREE_MAIL_DOMAINS = {
    "126",
    "163",
    "aol",
    "foxmail",
    "gmail",
    "hotmail",
    "icloud",
    "live",
    "msn",
    "outlook",
    "protonmail",
    "qq",
    "sina",
    "sohu",
    "yahoo",
}
SECOND_LEVEL_SUFFIXES = {"co", "com", "net", "org", "gov", "edu", "ac"}
GITHUB_REPO_URL = "https://github.com/Spyro043/FOXMAIL-Automatically-send-emails-in-batches"
AUTHOR_NAME = "Spyro043"
DEFAULT_BODY_FONT = "Arial"
DEFAULT_BODY_SIZE = "11"
THEMES = {
    "石墨蓝": {
        "bg": "#eef3f8",
        "surface": "#ffffff",
        "surface_alt": "#f7f9fc",
        "border": "#cfd9e6",
        "text": "#172033",
        "muted": "#667085",
        "accent": "#1f5eff",
        "accent_hover": "#174bd1",
        "accent_pressed": "#123a9d",
        "count": "#0f766e",
        "field": "#ffffff",
    },
    "曜石灰": {
        "bg": "#edf0f2",
        "surface": "#ffffff",
        "surface_alt": "#f5f6f7",
        "border": "#c9ced6",
        "text": "#18181b",
        "muted": "#626b76",
        "accent": "#2f3a4a",
        "accent_hover": "#1f2937",
        "accent_pressed": "#111827",
        "count": "#475569",
        "field": "#ffffff",
    },
    "翡翠绿": {
        "bg": "#edf7f3",
        "surface": "#ffffff",
        "surface_alt": "#f5fbf8",
        "border": "#c9dfd7",
        "text": "#10231d",
        "muted": "#60746d",
        "accent": "#087f5b",
        "accent_hover": "#066b4d",
        "accent_pressed": "#045940",
        "count": "#087f5b",
        "field": "#ffffff",
    },
    "暖白金": {
        "bg": "#f5f2ed",
        "surface": "#fffdf9",
        "surface_alt": "#faf7f0",
        "border": "#ded6c8",
        "text": "#2a241d",
        "muted": "#776b5f",
        "accent": "#9a6b24",
        "accent_hover": "#7f581d",
        "accent_pressed": "#624314",
        "count": "#7a5c26",
        "field": "#fffdf9",
    },
}
COMPANY_NAME_HINTS = {
    "ag",
    "as",
    "bv",
    "co",
    "company",
    "corp",
    "corporation",
    "gmbh",
    "group",
    "inc",
    "limited",
    "llc",
    "ltd",
    "oy",
    "plc",
    "pte",
    "sarl",
    "spa",
}
NAME_PREFIXES = {"dr", "mr", "mrs", "ms", "miss", "prof"}


def resource_path(relative_path):
    base_path = getattr(sys, "_MEIPASS", os.path.abspath("."))
    return os.path.join(base_path, relative_path)


def normalize_header(value):
    value = str(value or "").strip()
    return value if value else "未命名列"


def unique_headers(headers):
    seen = {}
    result = []
    for header in headers:
        base = normalize_header(header)
        count = seen.get(base, 0)
        seen[base] = count + 1
        result.append(base if count == 0 else f"{base}_{count + 1}")
    return result


def column_letters_to_index(ref):
    letters = "".join(ch for ch in ref if ch.isalpha())
    index = 0
    for ch in letters:
        index = index * 26 + (ord(ch.upper()) - 64)
    return index - 1


def read_shared_strings(zf):
    try:
        xml = zf.read("xl/sharedStrings.xml")
    except KeyError:
        return []
    root = ET.fromstring(xml)
    ns = {"a": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
    values = []
    for si in root.findall("a:si", ns):
        pieces = []
        for text in si.findall(".//a:t", ns):
            pieces.append(text.text or "")
        values.append("".join(pieces))
    return values


def first_sheet_path(zf):
    workbook = ET.fromstring(zf.read("xl/workbook.xml"))
    rels = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
    ns = {
        "a": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
        "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
        "rel": "http://schemas.openxmlformats.org/package/2006/relationships",
    }
    sheet = workbook.find("a:sheets/a:sheet", ns)
    if sheet is None:
        raise ValueError("Excel 文件中没有可读取的工作表。")
    rel_id = sheet.attrib.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id")
    for rel in rels.findall("rel:Relationship", ns):
        if rel.attrib.get("Id") == rel_id:
            target = rel.attrib["Target"].lstrip("/")
            if not target.startswith("xl/"):
                target = "xl/" + target
            return target.replace("\\", "/")
    raise ValueError("无法定位 Excel 的第一个工作表。")


def cell_value(cell, shared_strings):
    cell_type = cell.attrib.get("t")
    if cell_type == "inlineStr":
        texts = [node.text or "" for node in cell.findall(".//{http://schemas.openxmlformats.org/spreadsheetml/2006/main}t")]
        return "".join(texts).strip()
    value_node = cell.find("{http://schemas.openxmlformats.org/spreadsheetml/2006/main}v")
    if value_node is None:
        return ""
    raw = value_node.text or ""
    if cell_type == "s":
        try:
            return shared_strings[int(raw)].strip()
        except (ValueError, IndexError):
            return ""
    return raw.strip()


def read_xlsx(path):
    with zipfile.ZipFile(path) as zf:
        shared_strings = read_shared_strings(zf)
        sheet_xml = zf.read(first_sheet_path(zf))
    root = ET.fromstring(sheet_xml)
    ns = {"a": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
    table = []
    for row in root.findall(".//a:sheetData/a:row", ns):
        values_by_index = {}
        max_index = -1
        for cell in row.findall("a:c", ns):
            index = column_letters_to_index(cell.attrib.get("r", "A1"))
            values_by_index[index] = cell_value(cell, shared_strings)
            max_index = max(max_index, index)
        if max_index >= 0:
            values = [values_by_index.get(i, "") for i in range(max_index + 1)]
            if any(str(value).strip() for value in values):
                table.append(values)
    return rows_from_table(table)


def read_csv_file(path):
    for encoding in ("utf-8-sig", "gbk", "utf-8"):
        try:
            with open(path, newline="", encoding=encoding) as handle:
                return rows_from_table(list(csv.reader(handle)))
        except UnicodeDecodeError:
            continue
    raise ValueError("无法识别 CSV 文件编码，请另存为 UTF-8 或 Excel xlsx 后重试。")


def rows_from_table(table):
    if not table:
        return [], []
    header_index = 0
    for i, row in enumerate(table[:20]):
        if sum(1 for value in row if str(value).strip()) >= 2:
            header_index = i
            break
    width = max(len(row) for row in table[header_index:])
    headers = unique_headers((table[header_index] + [""] * width)[:width])
    rows = []
    for raw_row in table[header_index + 1 :]:
        padded = (raw_row + [""] * width)[:width]
        row = {headers[i]: str(padded[i]).strip() for i in range(width)}
        if any(row.values()):
            rows.append(row)
    return headers, rows


def read_contacts(path):
    ext = os.path.splitext(path)[1].lower()
    if ext == ".xlsx":
        return read_xlsx(path)
    if ext == ".csv":
        return read_csv_file(path)
    raise ValueError("目前支持 .xlsx 和 .csv 文件。请把 Excel 保存为 xlsx 格式。")


def detect_email_column(headers, rows):
    for header in headers:
        if any(hint in header.lower() for hint in HEADER_EMAIL_HINTS):
            return header
    scores = []
    for header in headers:
        score = sum(1 for row in rows[:50] if EMAIL_RE.match(row.get(header, "")))
        scores.append((score, header))
    scores.sort(reverse=True)
    return scores[0][1] if scores and scores[0][0] else (headers[0] if headers else "")


def detect_name_column(headers):
    for header in headers:
        lowered = header.lower()
        if any(hint in lowered for hint in HEADER_NAME_HINTS):
            return header
    return headers[0] if headers else ""


def split_email(email):
    local, _, domain = email.strip().lower().partition("@")
    labels = [label for label in domain.split(".") if label]
    return local, labels


def significant_domain_label(labels):
    if not labels:
        return ""
    if len(labels) >= 3 and len(labels[-1]) == 2 and labels[-2] in SECOND_LEVEL_SUFFIXES:
        return labels[-3]
    if len(labels) >= 2:
        return labels[-2]
    return labels[0]


def humanize_identifier(value):
    cleaned = re.sub(r"[^a-zA-Z0-9]+", " ", value or "").strip()
    cleaned = re.sub(r"\s+", " ", cleaned)
    if not cleaned:
        return ""
    words = []
    for word in cleaned.split(" "):
        if word.isupper() or (len(word) <= 3 and word.isalpha()):
            words.append(word.upper())
        elif word.isdigit():
            words.append(word)
        else:
            words.append(word.capitalize())
    return " ".join(words)


def infer_name_from_email(email):
    local, labels = split_email(email)
    domain_name = significant_domain_label(labels)
    domain_display = humanize_identifier(domain_name)
    local_root = re.split(r"[+._\-]", local)[0]
    is_generic_mailbox = local_root in GENERIC_MAILBOX_NAMES or local in GENERIC_MAILBOX_NAMES
    is_free_domain = domain_name in FREE_MAIL_DOMAINS

    if is_generic_mailbox and domain_display and not is_free_domain:
        return f"{domain_display} company"

    local_display = humanize_identifier(local)
    if local_display and not is_generic_mailbox:
        return local_display

    if domain_display and not is_free_domain:
        return f"{domain_display} company"

    return local_display or email.split("@")[0]


def first_name_from_person_name(full_name):
    cleaned = re.sub(r"\s+", " ", (full_name or "").strip())
    if not cleaned:
        return ""
    if re.search(r"[\u4e00-\u9fff]", cleaned):
        return cleaned

    lowered_words = {word.strip(".,").lower() for word in cleaned.split()}
    if lowered_words & COMPANY_NAME_HINTS:
        return cleaned

    if "," in cleaned:
        parts = [part.strip() for part in cleaned.split(",") if part.strip()]
        if len(parts) >= 2:
            cleaned = parts[1]

    words = [word.strip() for word in cleaned.split() if word.strip()]
    while words and words[0].strip(".").lower() in NAME_PREFIXES:
        words.pop(0)
    if not words:
        return cleaned
    return words[0].strip(",")


def salutation_name_from_contact(raw_name, email):
    cleaned = re.sub(r"\s+", " ", (raw_name or "").strip())
    if not cleaned:
        return infer_name_from_email(email)
    if cleaned.lower().strip(".,") in GENERIC_MAILBOX_NAMES:
        return infer_name_from_email(email)
    return first_name_from_person_name(cleaned)


def template_fields(template):
    return {field for _, field, _, _ in Formatter().parse(template) if field}


def render_template(template, row, email, name):
    values = dict(row)
    values.update({key.lower(): value for key, value in row.items()})
    values["email"] = email
    values["邮箱"] = email
    values["name"] = name
    values["姓名"] = name
    try:
        return template.format_map(DefaultDict(values))
    except Exception:
        return template


def normalize_email_body(body):
    return "\r\n".join(str(body or "").replace("\r\n", "\n").replace("\r", "\n").split("\n"))


def build_mailto(email, subject, body=None):
    params = {"subject": subject}
    if body is not None:
        params["body"] = normalize_email_body(body)
    query = urllib.parse.urlencode(params, quote_via=urllib.parse.quote)
    return f"mailto:{urllib.parse.quote(email)}?{query}"


def wrap_html_document(html_body):
    return (
        "<!doctype html><html><head><meta charset=\"utf-8\"></head>"
        f"<body>{html_body}</body></html>"
    )


def image_subtype_from_content_type(content_type, fallback_path=""):
    if content_type and "/" in content_type:
        return content_type.split("/", 1)[1].split(";", 1)[0].strip() or "png"
    guessed = mimetypes.guess_type(fallback_path)[0] or "image/png"
    return guessed.split("/", 1)[1]


def load_image_reference(src):
    src = html.unescape((src or "").strip())
    if not src or src.lower().startswith("cid:"):
        return None

    data_match = re.match(r"data:(image/[^;]+);base64,(.+)", src, flags=re.I | re.S)
    if data_match:
        try:
            return base64.b64decode(data_match.group(2)), image_subtype_from_content_type(data_match.group(1))
        except Exception:
            return None

    if src.lower().startswith(("http://", "https://")):
        try:
            request = urllib.request.Request(src, headers={"User-Agent": "Mozilla/5.0"})
            with urllib.request.urlopen(request, timeout=20) as response:
                content_type = response.headers.get("Content-Type", "")
                return response.read(), image_subtype_from_content_type(content_type, src)
        except Exception:
            return None

    parsed = urllib.parse.urlparse(src)
    if parsed.scheme.lower() == "file":
        path = urllib.request.url2pathname(parsed.path)
        if re.match(r"^/[A-Za-z]:/", path):
            path = path[1:]
    else:
        path = src
    path = os.path.expandvars(os.path.expanduser(path))
    if os.path.exists(path):
        try:
            with open(path, "rb") as handle:
                return handle.read(), image_subtype_from_content_type("", path)
        except Exception:
            return None
    return None


def embed_html_images(html_body):
    related_images = []

    def replace_src(match):
        quote = match.group("quote")
        src = match.group("src")
        image = load_image_reference(src)
        if not image:
            return match.group(0)
        data, subtype = image
        cid = make_msgid(domain="foxmail-bulk-mailer.local")[1:-1]
        related_images.append({"cid": cid, "data": data, "subtype": subtype})
        return f'{match.group("prefix")}{quote}cid:{cid}{quote}'

    pattern = re.compile(
        r"(?P<prefix><img\b[^>]*?\bsrc\s*=\s*)(?P<quote>['\"])(?P<src>.*?)(?P=quote)",
        flags=re.I | re.S,
    )
    return pattern.sub(replace_src, html_body), related_images


def read_file_payload(path):
    with open(path, "rb") as handle:
        data = handle.read()
    content_type = mimetypes.guess_type(path)[0] or "application/octet-stream"
    maintype, subtype = content_type.split("/", 1)
    return data, maintype, subtype


def inline_images_to_html(image_paths):
    blocks = []
    for index, path in enumerate(image_paths or [], start=1):
        if not os.path.exists(path):
            continue
        src = pathlib_path_to_file_url(path)
        blocks.append(
            f"<p style=\"margin:14px 0 14px 0;\">"
            f"<img src=\"{html.escape(src, quote=True)}\" "
            f"alt=\"inline-image-{index}\" style=\"max-width:680px; height:auto; display:block;\"></p>"
        )
    return "\n".join(blocks)


def pathlib_path_to_file_url(path):
    absolute = os.path.abspath(path)
    return urllib.parse.urljoin("file:", urllib.request.pathname2url(absolute))


def build_smtp_message(sender_email, sender_name, recipient_email, subject, plain_body, html_body, attachment_paths=None):
    message = EmailMessage()
    message["From"] = formataddr((sender_name.strip() or sender_email, sender_email))
    message["To"] = recipient_email
    message["Subject"] = subject
    message.set_content(normalize_email_body(plain_body))
    html_body, related_images = embed_html_images(wrap_html_document(html_body))
    message.add_alternative(html_body, subtype="html")
    html_part = message.get_payload()[-1]
    for image in related_images:
        html_part.add_related(
            image["data"],
            maintype="image",
            subtype=image["subtype"],
            cid=f"<{image['cid']}>",
        )
    for path in attachment_paths or []:
        if not os.path.exists(path):
            continue
        data, maintype, subtype = read_file_payload(path)
        message.add_attachment(data, maintype=maintype, subtype=subtype, filename=os.path.basename(path))
    return message


def open_smtp_connection(server, port, security):
    security = (security or "SSL").upper()
    timeout = 30
    if security == "SSL":
        return smtplib.SMTP_SSL(server, port, timeout=timeout, context=ssl.create_default_context())
    smtp = smtplib.SMTP(server, port, timeout=timeout)
    smtp.ehlo()
    if security == "STARTTLS":
        smtp.starttls(context=ssl.create_default_context())
        smtp.ehlo()
    return smtp


def set_windows_clipboard(html_body, plain_text):
    if sys.platform != "win32":
        return False
    plain_text = normalize_email_body(plain_text)

    user32 = ctypes.windll.user32
    kernel32 = ctypes.windll.kernel32
    user32.OpenClipboard.argtypes = [ctypes.c_void_p]
    user32.OpenClipboard.restype = ctypes.c_bool
    user32.EmptyClipboard.restype = ctypes.c_bool
    user32.CloseClipboard.restype = ctypes.c_bool
    user32.SetClipboardData.argtypes = [ctypes.c_uint, ctypes.c_void_p]
    user32.SetClipboardData.restype = ctypes.c_void_p
    user32.RegisterClipboardFormatW.argtypes = [ctypes.c_wchar_p]
    user32.RegisterClipboardFormatW.restype = ctypes.c_uint
    kernel32.GlobalAlloc.argtypes = [ctypes.c_uint, ctypes.c_size_t]
    kernel32.GlobalAlloc.restype = ctypes.c_void_p
    kernel32.GlobalLock.argtypes = [ctypes.c_void_p]
    kernel32.GlobalLock.restype = ctypes.c_void_p
    kernel32.GlobalUnlock.argtypes = [ctypes.c_void_p]
    kernel32.GlobalUnlock.restype = ctypes.c_bool
    cf_html = user32.RegisterClipboardFormatW("HTML Format")
    cf_unicode = 13
    gmem_moveable = 0x0002

    html_document = f"<html><body><!--StartFragment-->{html_body}<!--EndFragment--></body></html>"
    header_template = (
        "Version:0.9\r\n"
        "StartHTML:{start_html:010d}\r\n"
        "EndHTML:{end_html:010d}\r\n"
        "StartFragment:{start_fragment:010d}\r\n"
        "EndFragment:{end_fragment:010d}\r\n"
    )
    dummy_header = header_template.format(start_html=0, end_html=0, start_fragment=0, end_fragment=0)
    start_html = len(dummy_header.encode("utf-8"))
    start_fragment = start_html + html_document.index("<!--StartFragment-->") + len("<!--StartFragment-->")
    end_fragment = start_html + html_document.index("<!--EndFragment-->")
    end_html = start_html + len(html_document.encode("utf-8"))
    clipboard_html = header_template.format(
        start_html=start_html,
        end_html=end_html,
        start_fragment=start_fragment,
        end_fragment=end_fragment,
    ) + html_document

    def global_copy(data):
        handle = kernel32.GlobalAlloc(gmem_moveable, len(data))
        if not handle:
            raise OSError("GlobalAlloc failed")
        locked = kernel32.GlobalLock(handle)
        if not locked:
            raise OSError("GlobalLock failed")
        ctypes.memmove(locked, data, len(data))
        kernel32.GlobalUnlock(handle)
        return handle

    if not user32.OpenClipboard(None):
        return False
    try:
        user32.EmptyClipboard()
        html_handle = global_copy(clipboard_html.encode("utf-8") + b"\0")
        plain_handle = global_copy(plain_text.encode("utf-16le") + b"\0\0")
        user32.SetClipboardData(cf_html, html_handle)
        user32.SetClipboardData(cf_unicode, plain_handle)
        return True
    finally:
        user32.CloseClipboard()


def get_windows_clipboard_html():
    if sys.platform != "win32":
        return ""

    user32 = ctypes.windll.user32
    kernel32 = ctypes.windll.kernel32
    user32.OpenClipboard.argtypes = [ctypes.c_void_p]
    user32.OpenClipboard.restype = ctypes.c_bool
    user32.CloseClipboard.restype = ctypes.c_bool
    user32.RegisterClipboardFormatW.argtypes = [ctypes.c_wchar_p]
    user32.RegisterClipboardFormatW.restype = ctypes.c_uint
    user32.IsClipboardFormatAvailable.argtypes = [ctypes.c_uint]
    user32.IsClipboardFormatAvailable.restype = ctypes.c_bool
    user32.GetClipboardData.argtypes = [ctypes.c_uint]
    user32.GetClipboardData.restype = ctypes.c_void_p
    kernel32.GlobalLock.argtypes = [ctypes.c_void_p]
    kernel32.GlobalLock.restype = ctypes.c_void_p
    kernel32.GlobalUnlock.argtypes = [ctypes.c_void_p]
    kernel32.GlobalUnlock.restype = ctypes.c_bool

    cf_html = user32.RegisterClipboardFormatW("HTML Format")
    if not user32.IsClipboardFormatAvailable(cf_html):
        return ""
    if not user32.OpenClipboard(None):
        return ""
    try:
        handle = user32.GetClipboardData(cf_html)
        if not handle:
            return ""
        locked = kernel32.GlobalLock(handle)
        if not locked:
            return ""
        try:
            raw = ctypes.string_at(locked)
        finally:
            kernel32.GlobalUnlock(handle)
    finally:
        user32.CloseClipboard()

    text = raw.decode("utf-8", errors="replace")
    source_match = re.search(r"SourceURL:(.+)", text)
    source_url = source_match.group(1).strip() if source_match else ""
    start_match = re.search(r"StartFragment:(\d+)", text)
    end_match = re.search(r"EndFragment:(\d+)", text)
    if start_match and end_match:
        start = int(start_match.group(1))
        end = int(end_match.group(1))
        fragment = raw[start:end].decode("utf-8", errors="replace").strip()
        return resolve_relative_html_urls(fragment, source_url)

    body_match = re.search(r"<body[^>]*>(.*?)</body>", text, flags=re.I | re.S)
    fragment = (body_match.group(1) if body_match else text).strip()
    return resolve_relative_html_urls(fragment, source_url)


def resolve_relative_html_urls(html_text, source_url):
    if not source_url:
        return html_text

    def replace_url(match):
        attr = match.group("attr")
        quote = match.group("quote")
        value = html.unescape(match.group("value").strip())
        if not value or re.match(r"^(https?:|file:|cid:|data:|mailto:|tel:)", value, flags=re.I):
            return match.group(0)
        absolute = urllib.parse.urljoin(source_url, value)
        return f"{attr}={quote}{html.escape(absolute, quote=True)}{quote}"

    return re.sub(
        r"(?P<attr>\b(?:src|href)\s*)=\s*(?P<quote>['\"])(?P<value>.*?)(?P=quote)",
        replace_url,
        html_text,
        flags=re.I | re.S,
    )


def send_ctrl_v():
    if sys.platform != "win32":
        return False
    user32 = ctypes.windll.user32
    keyeventf_keyup = 0x0002
    vk_control = 0x11
    vk_v = 0x56
    user32.keybd_event(vk_control, 0, 0, 0)
    user32.keybd_event(vk_v, 0, 0, 0)
    user32.keybd_event(vk_v, 0, keyeventf_keyup, 0)
    user32.keybd_event(vk_control, 0, keyeventf_keyup, 0)
    return True


def find_compose_window(subject):
    if sys.platform != "win32":
        return None

    user32 = ctypes.windll.user32
    user32.EnumWindows.argtypes = [ctypes.c_void_p, ctypes.c_void_p]
    user32.EnumWindows.restype = ctypes.c_bool
    user32.IsWindowVisible.argtypes = [ctypes.c_void_p]
    user32.IsWindowVisible.restype = ctypes.c_bool
    user32.GetWindowTextLengthW.argtypes = [ctypes.c_void_p]
    user32.GetWindowTextLengthW.restype = ctypes.c_int
    user32.GetWindowTextW.argtypes = [ctypes.c_void_p, ctypes.c_wchar_p, ctypes.c_int]
    user32.GetWindowTextW.restype = ctypes.c_int

    subject_matches = []
    fallback_matches = []
    subject = (subject or "").strip().lower()

    @ctypes.WINFUNCTYPE(ctypes.c_bool, ctypes.c_void_p, ctypes.c_void_p)
    def enum_proc(hwnd, _lparam):
        if not user32.IsWindowVisible(hwnd):
            return True
        length = user32.GetWindowTextLengthW(hwnd)
        if length <= 0:
            return True
        buffer = ctypes.create_unicode_buffer(length + 1)
        user32.GetWindowTextW(hwnd, buffer, length + 1)
        title = buffer.value
        lowered = title.lower()
        is_compose = "写邮件" in title or "compose" in lowered or "foxmail" in lowered
        has_subject = subject and subject in lowered
        if is_compose and has_subject:
            subject_matches.append(hwnd)
        elif is_compose and "写邮件" in title:
            fallback_matches.append(hwnd)
        return True

    user32.EnumWindows(enum_proc, None)
    if subject_matches:
        return subject_matches[-1]
    return fallback_matches[-1] if fallback_matches else None


def click_window_body(hwnd):
    if sys.platform != "win32" or not hwnd:
        return False

    user32 = ctypes.windll.user32
    user32.ShowWindow.argtypes = [ctypes.c_void_p, ctypes.c_int]
    user32.SetForegroundWindow.argtypes = [ctypes.c_void_p]
    user32.GetWindowRect.argtypes = [ctypes.c_void_p, ctypes.POINTER(ctypes.wintypes.RECT)]
    user32.SetCursorPos.argtypes = [ctypes.c_int, ctypes.c_int]
    user32.mouse_event.argtypes = [ctypes.c_uint, ctypes.c_uint, ctypes.c_uint, ctypes.c_uint, ctypes.c_void_p]

    rect = ctypes.wintypes.RECT()
    if not user32.GetWindowRect(hwnd, ctypes.byref(rect)):
        return False
    width = max(1, rect.right - rect.left)
    height = max(1, rect.bottom - rect.top)
    x = rect.left + min(max(45, int(width * 0.04)), width - 20)
    y = rect.top + min(max(290, int(height * 0.38)), height - 80)

    user32.ShowWindow(hwnd, 9)
    user32.SetForegroundWindow(hwnd)
    time.sleep(0.25)
    user32.SetCursorPos(x, y)
    user32.mouse_event(0x0002, 0, 0, 0, None)
    user32.mouse_event(0x0004, 0, 0, 0, None)
    time.sleep(0.2)
    return True


def paste_into_compose_window(subject, wait_seconds):
    deadline = time.time() + max(0.5, wait_seconds)
    hwnd = None
    while time.time() < deadline:
        hwnd = find_compose_window(subject)
        if hwnd:
            break
        time.sleep(0.2)
    if hwnd:
        click_window_body(hwnd)
    else:
        time.sleep(max(0.5, wait_seconds))
    return send_ctrl_v()


class DefaultDict(dict):
    def __missing__(self, key):
        return "{" + key + "}"


class BulkMailerApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Foxmail 批量邮件助手")
        self.root.geometry("1080x760")
        self.root.minsize(980, 680)

        self.file_path = StringVar()
        self.email_column = StringVar()
        self.name_column = StringVar()
        self.send_mode = StringVar(value="SMTP直接发送")
        self.smtp_server = StringVar(value="smtp.263.net")
        self.smtp_port = StringVar(value="465")
        self.smtp_security = StringVar(value="SSL")
        self.smtp_user = StringVar()
        self.smtp_password = StringVar()
        self.sender_name = StringVar(value=AUTHOR_NAME)
        self.theme_name = StringVar(value="石墨蓝")
        self.delay_seconds = StringVar(value="2")
        self.paste_wait_seconds = StringVar(value="2.5")
        self.subject = StringVar(value="您好")
        self.salutation = StringVar(value="Dear {姓名},")
        self.range_start = StringVar()
        self.range_end = StringVar()
        self.selected_count_text = StringVar(value="已选择 0 / 0")
        self.editor_font = StringVar(value=DEFAULT_BODY_FONT)
        self.editor_size = StringVar(value=DEFAULT_BODY_SIZE)
        self.signature_html_status = StringVar(value="未导入 HTML 签名")
        self.signature_html = ""
        self.attachment_paths = []
        self.inline_image_paths = []
        self.headers = []
        self.rows = []
        self.selected_indices = set()
        self.last_clicked_index = None
        self.worker = None
        self.stop_requested = False

        self.build_ui()

    def build_ui(self):
        self.configure_style()

        page = ttk.Frame(self.root)
        page.pack(fill=BOTH, expand=True)
        self.page_canvas = Canvas(page, highlightthickness=0, background="#f4f6f8")
        page_scrollbar = ttk.Scrollbar(page, orient="vertical", command=self.page_canvas.yview)
        self.page_canvas.configure(yscrollcommand=page_scrollbar.set)
        page_scrollbar.pack(side=RIGHT, fill="y")
        self.page_canvas.pack(side=LEFT, fill=BOTH, expand=True)

        shell = ttk.Frame(self.page_canvas, padding=14)
        self.page_window = self.page_canvas.create_window((0, 0), window=shell, anchor="nw")
        shell.bind("<Configure>", self.update_page_scrollregion)
        self.page_canvas.bind("<Configure>", self.resize_page_window)
        self.page_canvas.bind_all("<MouseWheel>", self.on_mousewheel)
        self.root.bind("<Prior>", lambda _event: self.page_canvas.yview_scroll(-1, "pages"))
        self.root.bind("<Next>", lambda _event: self.page_canvas.yview_scroll(1, "pages"))
        self.root.bind("<Home>", lambda _event: self.page_canvas.yview_moveto(0))
        self.root.bind("<End>", lambda _event: self.page_canvas.yview_moveto(1))

        header = ttk.Frame(shell)
        header.pack(fill=X)
        ttk.Label(header, text="Foxmail 批量邮件助手", style="Title.TLabel").pack(side=LEFT)
        ttk.Label(header, text="主题").pack(side=RIGHT, padx=(10, 4))
        self.theme_combo = ttk.Combobox(
            header,
            textvariable=self.theme_name,
            state="readonly",
            values=tuple(THEMES.keys()),
            width=10,
        )
        self.theme_combo.pack(side=RIGHT)
        self.theme_combo.bind("<<ComboboxSelected>>", lambda _event: self.apply_theme())
        ttk.Label(header, text=f"Author: {AUTHOR_NAME}", style="Muted.TLabel").pack(side=RIGHT)

        file_card = ttk.LabelFrame(shell, text="客户文件", padding=10)
        file_card.pack(fill=X, pady=10)
        ttk.Entry(file_card, textvariable=self.file_path).pack(side=LEFT, fill=X, expand=True)
        ttk.Button(file_card, text="选择 Excel/CSV", command=self.choose_file).pack(side=RIGHT, padx=8)

        options = ttk.Frame(shell)
        options.pack(fill=X, pady=(0, 10))
        ttk.Label(options, text="邮箱列").pack(side=LEFT)
        self.email_combo = ttk.Combobox(options, textvariable=self.email_column, state="readonly", width=18)
        self.email_combo.pack(side=LEFT, padx=8)
        self.email_combo.bind("<<ComboboxSelected>>", lambda _event: self.refresh_preview())
        ttk.Label(options, text="姓名列").pack(side=LEFT)
        self.name_combo = ttk.Combobox(options, textvariable=self.name_column, state="readonly", width=18)
        self.name_combo.pack(side=LEFT, padx=8)
        self.name_combo.bind("<<ComboboxSelected>>", lambda _event: self.refresh_preview())
        ttk.Label(options, text="每封间隔秒").pack(side=LEFT)
        ttk.Entry(options, textvariable=self.delay_seconds, width=6).pack(side=LEFT, padx=6)
        ttk.Label(options, text="粘贴等待秒").pack(side=LEFT, padx=(8, 0))
        ttk.Entry(options, textvariable=self.paste_wait_seconds, width=6).pack(side=LEFT, padx=6)
        ttk.Label(options, textvariable=self.selected_count_text, style="Count.TLabel").pack(side=RIGHT)

        account = ttk.LabelFrame(shell, text="发送方式与 263 邮箱账号", padding=10)
        account.pack(fill=X, pady=(0, 10))
        account_row1 = ttk.Frame(account)
        account_row1.pack(fill=X)
        account_row2 = ttk.Frame(account)
        account_row2.pack(fill=X, pady=(8, 0))
        ttk.Label(account_row1, text="方式").pack(side=LEFT)
        self.mode_combo = ttk.Combobox(
            account_row1,
            textvariable=self.send_mode,
            state="readonly",
            values=("SMTP直接发送", "Foxmail草稿模式"),
            width=14,
        )
        self.mode_combo.pack(side=LEFT, padx=6)
        ttk.Label(account_row1, text="发件邮箱").pack(side=LEFT, padx=(10, 4))
        ttk.Entry(account_row1, textvariable=self.smtp_user, width=28).pack(side=LEFT)
        ttk.Label(account_row1, text="密码/授权码").pack(side=LEFT, padx=(10, 4))
        ttk.Entry(account_row1, textvariable=self.smtp_password, show="*", width=22).pack(side=LEFT)
        ttk.Label(account_row1, text="发件人名").pack(side=LEFT, padx=(10, 4))
        ttk.Entry(account_row1, textvariable=self.sender_name, width=18).pack(side=LEFT)
        ttk.Label(account_row2, text="SMTP服务器").pack(side=LEFT)
        ttk.Entry(account_row2, textvariable=self.smtp_server, width=22).pack(side=LEFT, padx=6)
        ttk.Label(account_row2, text="端口").pack(side=LEFT, padx=(8, 4))
        ttk.Entry(account_row2, textvariable=self.smtp_port, width=6).pack(side=LEFT)
        ttk.Label(account_row2, text="加密").pack(side=LEFT, padx=(8, 4))
        ttk.Combobox(account_row2, textvariable=self.smtp_security, state="readonly", values=("SSL", "STARTTLS", "无加密"), width=8).pack(side=LEFT)
        ttk.Button(account_row2, text="测试登录", command=self.test_smtp_login).pack(side=LEFT, padx=10)

        editor = ttk.Frame(shell)
        editor.pack(fill=BOTH, expand=True)

        left = ttk.LabelFrame(editor, text="邮件内容", padding=10)
        left.pack(side=LEFT, fill=BOTH, expand=True, padx=(0, 10))
        ttk.Label(left, text="邮件主题").pack(anchor="w")
        ttk.Entry(left, textvariable=self.subject).pack(fill=X, pady=(4, 10))
        ttk.Label(left, text="自动添加的开头称呼").pack(anchor="w")
        ttk.Entry(left, textvariable=self.salutation).pack(fill=X, pady=(4, 10))
        ttk.Label(left, text="正文内容").pack(anchor="w")
        toolbar = ttk.Frame(left)
        toolbar.pack(fill=X, pady=(4, 6))
        font_names = sorted({name for name in font.families() if not name.startswith("@")})
        common_fonts = [name for name in ("Arial", "Calibri", "Times New Roman", "Microsoft YaHei UI", "Microsoft YaHei") if name in font_names]
        self.font_combo = ttk.Combobox(toolbar, textvariable=self.editor_font, values=common_fonts + font_names, width=20)
        self.font_combo.pack(side=LEFT)
        self.font_combo.bind("<<ComboboxSelected>>", lambda _event: self.apply_font())
        self.size_combo = ttk.Combobox(toolbar, textvariable=self.editor_size, values=("9", "10", "10.5", "11", "12", "14", "16", "18", "20", "24"), width=6)
        self.size_combo.pack(side=LEFT, padx=6)
        self.size_combo.bind("<<ComboboxSelected>>", lambda _event: self.apply_size())
        ttk.Button(toolbar, text="B", command=self.apply_bold).pack(side=LEFT)
        ttk.Button(toolbar, text="I", command=self.apply_italic).pack(side=LEFT, padx=(6, 0))
        ttk.Button(toolbar, text="U", command=self.apply_underline).pack(side=LEFT, padx=(6, 0))
        ttk.Button(toolbar, text="颜色", command=self.apply_color).pack(side=LEFT, padx=6)
        self.body = Text(left, height=8, wrap="word", relief="solid", borderwidth=1, padx=8, pady=8)
        self.body.pack(fill=BOTH, expand=True, pady=6)
        self.body.configure(font=(DEFAULT_BODY_FONT, 11))
        self.body.tag_configure("bold", font=(DEFAULT_BODY_FONT, 11, "bold"))
        self.body.tag_configure("italic", font=(DEFAULT_BODY_FONT, 11, "italic"))
        self.body.tag_configure("underline", underline=True)
        self.body.insert(
            "1.0",
            "这里填写您想发送给客户的邮件内容。\n\n祝好！",
        )
        signature_header = ttk.Frame(left)
        signature_header.pack(fill=X, pady=(8, 0))
        ttk.Label(signature_header, text="签名模板（SMTP 直接发送时自动追加）").pack(side=LEFT)
        ttk.Label(signature_header, textvariable=self.signature_html_status, style="Muted.TLabel").pack(side=RIGHT)
        signature_tools = ttk.Frame(left)
        signature_tools.pack(fill=X, pady=(4, 0))
        ttk.Button(signature_tools, text="从剪贴板导入 HTML 签名", command=self.import_html_signature).pack(side=LEFT)
        ttk.Button(signature_tools, text="清除 HTML 签名", command=self.clear_html_signature).pack(side=LEFT, padx=6)
        ttk.Button(signature_tools, text="诊断 HTML 签名", command=self.diagnose_html_signature).pack(side=LEFT)
        self.signature = Text(left, height=5, wrap="word", relief="solid", borderwidth=1, padx=8, pady=8)
        self.signature.pack(fill=X, pady=6)
        self.signature.configure(font=(DEFAULT_BODY_FONT, 10))
        self.signature.insert(
            "1.0",
            "Best regards,\nSpyro Yu\nSenior Sales\nyuxl@tx-tec.com",
        )

        media = ttk.LabelFrame(left, text="附件与正文图片（SMTP 直接发送）", padding=8)
        media.pack(fill=X, pady=(8, 0))
        media_actions = ttk.Frame(media)
        media_actions.pack(fill=X)
        ttk.Button(media_actions, text="添加附件", command=self.add_attachments).pack(side=LEFT)
        ttk.Button(media_actions, text="清空附件", command=self.clear_attachments).pack(side=LEFT, padx=6)
        ttk.Button(media_actions, text="添加正文图片", command=self.add_inline_images).pack(side=LEFT, padx=(14, 0))
        ttk.Button(media_actions, text="清空正文图片", command=self.clear_inline_images).pack(side=LEFT, padx=6)
        media_lists = ttk.Frame(media)
        media_lists.pack(fill=X, pady=(6, 0))
        self.attachment_list = Listbox(media_lists, height=3, relief="solid", borderwidth=1)
        self.attachment_list.pack(side=LEFT, fill=X, expand=True, padx=(0, 6))
        self.inline_image_list = Listbox(media_lists, height=3, relief="solid", borderwidth=1)
        self.inline_image_list.pack(side=LEFT, fill=X, expand=True, padx=(6, 0))

        right = ttk.LabelFrame(editor, text="客户选择", padding=10)
        right.pack(side=RIGHT, fill=BOTH, expand=True)

        select_bar = ttk.Frame(right)
        select_bar.pack(fill=X, pady=(0, 8))
        ttk.Button(select_bar, text="全选", command=self.select_all).pack(side=LEFT)
        ttk.Button(select_bar, text="全不选", command=self.select_none).pack(side=LEFT, padx=6)
        ttk.Label(select_bar, text="Excel 行号").pack(side=LEFT, padx=(10, 4))
        ttk.Entry(select_bar, textvariable=self.range_start, width=6).pack(side=LEFT)
        ttk.Label(select_bar, text="到").pack(side=LEFT, padx=4)
        ttk.Entry(select_bar, textvariable=self.range_end, width=6).pack(side=LEFT)
        ttk.Button(select_bar, text="选择范围", command=self.select_range).pack(side=LEFT, padx=6)

        list_frame = ttk.Frame(right)
        list_frame.pack(fill=BOTH, expand=True)
        self.preview = ttk.Treeview(
            list_frame,
            columns=("selected", "excel_row", "name", "email", "status"),
            show="headings",
            selectmode="none",
            height=12,
        )
        self.preview.heading("selected", text="发送")
        self.preview.heading("excel_row", text="Excel行")
        self.preview.heading("name", text="称呼")
        self.preview.heading("email", text="邮箱")
        self.preview.heading("status", text="状态")
        self.preview.column("selected", width=54, anchor="center", stretch=False)
        self.preview.column("excel_row", width=68, anchor="center", stretch=False)
        self.preview.column("name", width=150)
        self.preview.column("email", width=250)
        self.preview.column("status", width=90, anchor="center", stretch=False)
        scrollbar = ttk.Scrollbar(list_frame, orient="vertical", command=self.preview.yview)
        self.preview.configure(yscrollcommand=scrollbar.set)
        self.preview.pack(side=LEFT, fill=BOTH, expand=True)
        scrollbar.pack(side=RIGHT, fill="y")
        self.preview.bind("<Button-1>", self.on_preview_click)

        action = ttk.Frame(shell)
        action.pack(fill=X, pady=10)
        ttk.Button(action, text="重新读取", command=self.load_file).pack(side=LEFT)
        ttk.Button(action, text="预览第一封已选邮件", command=self.preview_first).pack(side=LEFT, padx=8)
        ttk.Button(action, text="开始处理已选邮件", command=self.start_sending, style="Accent.TButton").pack(side=LEFT)
        ttk.Button(action, text="停止", command=self.stop_sending).pack(side=LEFT, padx=8)

        log_frame = ttk.LabelFrame(shell, text="运行记录", padding=10)
        log_frame.pack(fill=BOTH)
        self.log_box = Listbox(log_frame, height=5, relief="solid", borderwidth=1)
        self.log_box.pack(fill=BOTH, expand=True, pady=4)
        footer = ttk.Frame(shell)
        footer.pack(fill=X)
        ttk.Label(footer, text=f"GitHub: {GITHUB_REPO_URL}", style="Link.TLabel").pack(side=LEFT)
        ttk.Label(footer, text=f"Powered by {AUTHOR_NAME}", style="Muted.TLabel").pack(side=RIGHT)
        self.apply_theme()

    def update_page_scrollregion(self, _event=None):
        self.page_canvas.configure(scrollregion=self.page_canvas.bbox("all"))

    def resize_page_window(self, event):
        self.page_canvas.itemconfigure(self.page_window, width=event.width)

    def on_mousewheel(self, event):
        self.page_canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")

    def configure_style(self):
        style = ttk.Style()
        try:
            style.theme_use("clam")
        except Exception:
            pass
        palette = THEMES.get(self.theme_name.get(), THEMES["石墨蓝"])
        self.root.configure(bg=palette["bg"])
        style.configure(".", font=("Microsoft YaHei UI", 9))
        style.configure("TFrame", background=palette["bg"])
        style.configure("TLabelframe", background=palette["bg"], bordercolor=palette["border"])
        style.configure("TLabelframe.Label", background=palette["bg"], foreground=palette["text"], font=("Microsoft YaHei UI", 10, "bold"))
        style.configure("TLabel", background=palette["bg"], foreground=palette["text"])
        style.configure("Title.TLabel", font=("Microsoft YaHei UI", 18, "bold"), foreground=palette["text"])
        style.configure("Muted.TLabel", foreground=palette["muted"])
        style.configure("Count.TLabel", foreground=palette["count"], font=("Microsoft YaHei UI", 10, "bold"))
        style.configure("Link.TLabel", foreground=palette["accent"])
        style.configure("TButton", padding=(10, 6))
        style.configure("Accent.TButton", foreground="#ffffff", background=palette["accent"])
        style.map("Accent.TButton", background=[("active", palette["accent_hover"]), ("pressed", palette["accent_pressed"])])
        style.configure("Treeview", rowheight=28, fieldbackground=palette["field"], background=palette["field"], foreground=palette["text"])
        style.configure("Treeview.Heading", font=("Microsoft YaHei UI", 9, "bold"), background=palette["surface_alt"], foreground=palette["text"])
        style.configure("TEntry", fieldbackground=palette["field"])
        style.configure("TCombobox", fieldbackground=palette["field"], background=palette["surface_alt"])

    def apply_theme(self):
        self.configure_style()
        palette = THEMES.get(self.theme_name.get(), THEMES["石墨蓝"])
        if hasattr(self, "page_canvas"):
            self.page_canvas.configure(background=palette["bg"])
        for widget_name in ("body", "signature"):
            widget = getattr(self, widget_name, None)
            if widget:
                widget.configure(
                    background=palette["field"],
                    foreground=palette["text"],
                    insertbackground=palette["text"],
                    selectbackground=palette["accent"],
                    selectforeground="#ffffff",
                )
        for widget_name in ("log_box", "attachment_list", "inline_image_list"):
            widget = getattr(self, widget_name, None)
            if widget:
                widget.configure(
                background=palette["field"],
                foreground=palette["text"],
                selectbackground=palette["accent"],
                selectforeground="#ffffff",
            )

    def refresh_media_lists(self):
        if hasattr(self, "attachment_list"):
            self.attachment_list.delete(0, END)
            for path in self.attachment_paths:
                self.attachment_list.insert(END, os.path.basename(path))
        if hasattr(self, "inline_image_list"):
            self.inline_image_list.delete(0, END)
            for path in self.inline_image_paths:
                self.inline_image_list.insert(END, os.path.basename(path))

    def add_attachments(self):
        paths = filedialog.askopenfilenames(title="选择邮件附件")
        for path in paths:
            if path and path not in self.attachment_paths:
                self.attachment_paths.append(path)
        self.refresh_media_lists()
        if paths:
            self.log(f"已添加 {len(paths)} 个附件。")

    def clear_attachments(self):
        self.attachment_paths.clear()
        self.refresh_media_lists()
        self.log("已清空附件。")

    def add_inline_images(self):
        paths = filedialog.askopenfilenames(
            title="选择插入正文的图片",
            filetypes=[("Images", "*.png *.jpg *.jpeg *.gif *.bmp *.webp"), ("All files", "*.*")],
        )
        for path in paths:
            if path and path not in self.inline_image_paths:
                self.inline_image_paths.append(path)
        self.refresh_media_lists()
        if paths:
            self.log(f"已添加 {len(paths)} 张正文图片。")

    def clear_inline_images(self):
        self.inline_image_paths.clear()
        self.refresh_media_lists()
        self.log("已清空正文图片。")

    def selected_text_range(self):
        try:
            return self.body.index("sel.first"), self.body.index("sel.last")
        except Exception:
            messagebox.showinfo("请选择文本", "请先选中正文中的文字，再点击格式按钮。")
            return None, None

    def safe_tag_part(self, value):
        return re.sub(r"[^a-zA-Z0-9]+", "_", str(value)).strip("_")

    def apply_font(self):
        start, end = self.selected_text_range()
        if not start:
            return
        font_name = self.editor_font.get().strip() or DEFAULT_BODY_FONT
        tag = "font_" + self.safe_tag_part(font_name)
        self.body.tag_configure(tag, font=(font_name, int(float(self.editor_size.get() or DEFAULT_BODY_SIZE))))
        self.body.tag_add(tag, start, end)

    def apply_size(self):
        start, end = self.selected_text_range()
        if not start:
            return
        try:
            size = int(float(self.editor_size.get()))
        except ValueError:
            size = int(float(DEFAULT_BODY_SIZE))
            self.editor_size.set(DEFAULT_BODY_SIZE)
        tag = f"size_{size}"
        self.body.tag_configure(tag, font=(self.editor_font.get() or DEFAULT_BODY_FONT, size))
        self.body.tag_add(tag, start, end)

    def apply_bold(self):
        start, end = self.selected_text_range()
        if not start:
            return
        self.body.tag_add("bold", start, end)

    def apply_italic(self):
        start, end = self.selected_text_range()
        if not start:
            return
        self.body.tag_add("italic", start, end)

    def apply_underline(self):
        start, end = self.selected_text_range()
        if not start:
            return
        self.body.tag_add("underline", start, end)

    def apply_color(self):
        start, end = self.selected_text_range()
        if not start:
            return
        color = colorchooser.askcolor(title="选择文字颜色")
        if not color or not color[1]:
            return
        tag = "color_" + color[1].lstrip("#")
        self.body.tag_configure(tag, foreground=color[1])
        self.body.tag_add(tag, start, end)

    def html_to_plain_text(self, html_text):
        text = re.sub(r"(?i)<\s*br\s*/?\s*>", "\n", html_text or "")
        text = re.sub(r"(?i)</\s*(p|div|tr|li|table|h[1-6])\s*>", "\n", text)
        text = re.sub(r"<[^>]+>", "", text)
        text = html.unescape(text)
        lines = [line.strip() for line in text.splitlines()]
        compact_lines = []
        previous_blank = False
        for line in lines:
            is_blank = not line
            if is_blank and previous_blank:
                continue
            compact_lines.append(line)
            previous_blank = is_blank
        return "\n".join(compact_lines).strip()

    def import_html_signature(self):
        html_signature = get_windows_clipboard_html()
        if not html_signature:
            messagebox.showwarning(
                "没有读取到 HTML 签名",
                "请先在网页签名生成器或 Foxmail 签名编辑器里选中完整签名并复制，然后再点击导入。",
            )
            return
        self.signature_html = html_signature
        plain_signature = self.html_to_plain_text(html_signature)
        self.signature.delete("1.0", END)
        self.signature.insert("1.0", plain_signature or "已导入 HTML 签名")
        image_count = len(re.findall(r"<img\b", html_signature, flags=re.I))
        link_count = len(re.findall(r"<a\b", html_signature, flags=re.I))
        self.signature_html_status.set(f"已导入 HTML 签名：{image_count} 图 / {link_count} 链接")
        self.log(f"已从剪贴板导入 HTML 签名：{image_count} 个图片引用，{link_count} 个链接。")

    def clear_html_signature(self):
        self.signature_html = ""
        self.signature_html_status.set("未导入 HTML 签名")
        self.log("已清除 HTML 签名，将使用文本签名模板。")

    def diagnose_html_signature(self):
        if not self.signature_html:
            messagebox.showinfo("HTML 签名诊断", "还没有导入 HTML 签名。")
            return
        image_sources = re.findall(r"<img\b[^>]*\bsrc\s*=\s*['\"](.*?)['\"]", self.signature_html, flags=re.I | re.S)
        links = re.findall(r"<a\b[^>]*\bhref\s*=\s*['\"](.*?)['\"]", self.signature_html, flags=re.I | re.S)
        lines = [
            f"HTML 长度：{len(self.signature_html)} 字符",
            f"图片数量：{len(image_sources)}",
            f"链接数量：{len(links)}",
            "",
            "前几个图片地址：",
        ]
        if image_sources:
            lines.extend(html.unescape(src)[:160] for src in image_sources[:5])
        else:
            lines.append("未发现 <img src=...>。如果你肉眼看到图片，但这里没有图片，说明网页复制没有把图片作为 HTML 资源放进剪贴板。")
        messagebox.showinfo("HTML 签名诊断", "\n".join(lines))

    def style_from_tags(self, tags):
        styles = {
            "font-family": DEFAULT_BODY_FONT,
            "font-size": f"{DEFAULT_BODY_SIZE}pt",
            "color": "#000000",
        }
        font_tag = next((tag for tag in tags if tag.startswith("font_")), "")
        size_tag = next((tag for tag in tags if tag.startswith("size_")), "")
        color_tag = next((tag for tag in tags if tag.startswith("color_")), "")
        if font_tag:
            styles["font-family"] = font_tag[5:].replace("_", " ")
        if size_tag:
            styles["font-size"] = size_tag[5:] + "pt"
        if color_tag:
            styles["color"] = "#" + color_tag[6:]
        if "bold" in tags:
            styles["font-weight"] = "bold"
        if "italic" in tags:
            styles["font-style"] = "italic"
        if "underline" in tags:
            styles["text-decoration"] = "underline"
        return "; ".join(f"{key}: {value}" for key, value in styles.items())

    def line_to_html(self, line_number, line_text):
        if line_text == "":
            return "<p style=\"margin:0 0 14px 0;\"><br></p>"
        pieces = []
        current_style = None
        current_text = []
        for offset, char in enumerate(line_text):
            index = f"{line_number}.{offset}"
            style = self.style_from_tags(self.body.tag_names(index))
            if current_style is None:
                current_style = style
            if style != current_style:
                pieces.append(f"<span style=\"{current_style}\">{html.escape(''.join(current_text))}</span>")
                current_text = []
                current_style = style
            current_text.append(char)
        if current_text:
            pieces.append(f"<span style=\"{current_style}\">{html.escape(''.join(current_text))}</span>")
        return f"<p style=\"margin:0 0 14px 0; line-height:1.45;\">{''.join(pieces)}</p>"

    def body_text_to_html(self):
        text = self.body.get("1.0", "end-1c")
        lines = text.split("\n")
        return "\n".join(self.line_to_html(i + 1, line) for i, line in enumerate(lines))

    def plain_text_to_html(self, text):
        lines = (text or "").split("\n")
        paragraphs = []
        for line in lines:
            if line.strip():
                paragraphs.append(
                    f"<p style=\"margin:0 0 8px 0; line-height:1.45; "
                    f"font-family:{DEFAULT_BODY_FONT}; font-size:{DEFAULT_BODY_SIZE}pt; color:#000000;\">"
                    f"{html.escape(line)}</p>"
                )
            else:
                paragraphs.append("<p style=\"margin:0 0 8px 0;\"><br></p>")
        return "\n".join(paragraphs)

    def signature_text_to_html(self, signature_content=None):
        if signature_content is None:
            signature_content = self.signature.get("1.0", "end-1c")
        signature_content = signature_content.strip()
        if not signature_content:
            return ""
        return (
            "<div style=\"margin-top:18px; padding-top:10px; border-top:1px solid #d9e1ea;\">"
            + self.plain_text_to_html(signature_content)
            + "</div>"
        )

    def current_signature_html(self, signature_content=None):
        if self.signature_html:
            return (
                "<div style=\"margin-top:18px; padding-top:10px; border-top:1px solid #d9e1ea;\">"
                + self.signature_html
                + "</div>"
            )
        return self.signature_text_to_html(signature_content)

    def build_html_body(self, row, email, name, salutation_template=None, body_html_content=None, signature_html_content=None):
        if salutation_template is None:
            salutation_template = self.salutation.get().strip()
        if body_html_content is None:
            body_html_content = self.body_text_to_html()
        if signature_html_content is None:
            signature_html_content = self.current_signature_html()
        salutation = html.escape(render_template(salutation_template, row, email, name))
        salutation_html = (
            f"<p style=\"margin:0 0 14px 0; line-height:1.45; "
            f"font-family:{DEFAULT_BODY_FONT}; font-size:{DEFAULT_BODY_SIZE}pt; color:#000000;\">{salutation}</p>"
        )
        return salutation_html + body_html_content + signature_html_content

    def log(self, text):
        self.log_box.insert(END, time.strftime("%H:%M:%S ") + text)
        self.log_box.see(END)
        self.root.update_idletasks()

    def choose_file(self):
        path = filedialog.askopenfilename(
            title="选择客户邮箱 Excel",
            filetypes=[("Excel/CSV", "*.xlsx *.csv"), ("Excel", "*.xlsx"), ("CSV", "*.csv"), ("All files", "*.*")],
        )
        if path:
            self.file_path.set(path)
            self.load_file()

    def load_file(self):
        path = self.file_path.get().strip()
        if not path:
            messagebox.showwarning("请选择文件", "请先选择 Excel 或 CSV 文件。")
            return
        try:
            headers, rows = read_contacts(path)
        except Exception as exc:
            messagebox.showerror("读取失败", str(exc))
            return
        self.headers = headers
        self.rows = rows
        self.email_combo["values"] = headers
        self.name_combo["values"] = headers
        self.email_column.set(detect_email_column(headers, rows))
        self.name_column.set(detect_name_column(headers))
        self.selected_indices = {index for index, row in enumerate(rows) if self.row_is_valid(row)}
        self.last_clicked_index = None
        self.refresh_preview()
        self.log(f"已读取 {len(rows)} 条客户记录，默认选中 {len(self.selected_indices)} 个有效邮箱。")

    def refresh_preview(self):
        for item in self.preview.get_children():
            self.preview.delete(item)
        email_col = self.email_column.get()
        name_col = self.name_column.get()
        for index, row in enumerate(self.rows):
            email = row.get(email_col, "").strip()
            is_valid = bool(EMAIL_RE.match(email))
            name = salutation_name_from_contact(row.get(name_col, ""), email) if is_valid else ""
            selected = "✓" if index in self.selected_indices and is_valid else ""
            status = "有效" if is_valid else "无效邮箱"
            self.preview.insert("", END, iid=str(index), values=(selected, index + 2, name, email, status))
        self.update_selected_count()

    def row_is_valid(self, row):
        email = row.get(self.email_column.get(), "").strip()
        return bool(EMAIL_RE.match(email))

    def update_selected_count(self):
        valid_count = sum(1 for row in self.rows if self.row_is_valid(row))
        selected_valid = sum(1 for index in self.selected_indices if 0 <= index < len(self.rows) and self.row_is_valid(self.rows[index]))
        self.selected_count_text.set(f"已选择 {selected_valid} / {valid_count}")

    def set_row_selected(self, index, selected):
        if not (0 <= index < len(self.rows)):
            return
        if not self.row_is_valid(self.rows[index]):
            return
        if selected:
            self.selected_indices.add(index)
        else:
            self.selected_indices.discard(index)
        if self.preview.exists(str(index)):
            values = list(self.preview.item(str(index), "values"))
            values[0] = "✓" if index in self.selected_indices else ""
            self.preview.item(str(index), values=values)
        self.update_selected_count()

    def on_preview_click(self, event):
        row_id = self.preview.identify_row(event.y)
        if not row_id:
            return "break"
        index = int(row_id)
        shift_pressed = bool(event.state & 0x0001)
        if shift_pressed and self.last_clicked_index is not None:
            start = min(self.last_clicked_index, index)
            end = max(self.last_clicked_index, index)
            for row_index in range(start, end + 1):
                self.set_row_selected(row_index, True)
        else:
            self.set_row_selected(index, index not in self.selected_indices)
        self.last_clicked_index = index
        return "break"

    def select_all(self):
        self.selected_indices = {index for index, row in enumerate(self.rows) if self.row_is_valid(row)}
        self.refresh_preview()
        self.log(f"已全选 {len(self.selected_indices)} 个有效邮箱。")

    def select_none(self):
        self.selected_indices.clear()
        self.refresh_preview()
        self.log("已取消全部选择。")

    def select_range(self):
        try:
            start_row = int(self.range_start.get())
            end_row = int(self.range_end.get())
        except ValueError:
            messagebox.showwarning("行号无效", "请输入数字行号，例如 2 到 50。")
            return
        if start_row > end_row:
            start_row, end_row = end_row, start_row
        self.selected_indices.clear()
        changed = 0
        for index, row in enumerate(self.rows):
            excel_row = index + 2
            if start_row <= excel_row <= end_row and self.row_is_valid(row):
                self.selected_indices.add(index)
                changed += 1
        self.refresh_preview()
        self.log(f"已按 Excel 行号 {start_row}-{end_row} 选择 {changed} 个有效邮箱。")

    def valid_contacts(self):
        email_col = self.email_column.get()
        name_col = self.name_column.get()
        contacts = []
        for index, row in enumerate(self.rows):
            if index not in self.selected_indices:
                continue
            email = row.get(email_col, "").strip()
            if not EMAIL_RE.match(email):
                continue
            name = salutation_name_from_contact(row.get(name_col, ""), email)
            contacts.append((row, email, name))
        return contacts

    def preview_first(self):
        contacts = self.valid_contacts()
        if not contacts:
            messagebox.showwarning("没有已选邮箱", "请先在客户列表中选择要发送的有效邮箱。")
            return
        row, email, name = contacts[0]
        subject = render_template(self.subject.get(), row, email, name)
        body = self.build_body(row, email, name)
        html_note = "\n\n[HTML 签名已附加，实际发送时会保留网页/Foxmail 复制来的签名格式。]" if self.signature_html else ""
        messagebox.showinfo("第一封邮件预览", f"收件人：{email}\n主题：{subject}\n\n{body}{html_note}")

    def smtp_settings(self):
        try:
            port = int(self.smtp_port.get())
        except ValueError:
            raise ValueError("SMTP 端口必须是数字，例如 465。")
        settings = {
            "server": self.smtp_server.get().strip(),
            "port": port,
            "security": self.smtp_security.get(),
            "user": self.smtp_user.get().strip(),
            "password": self.smtp_password.get(),
            "sender_name": self.sender_name.get().strip(),
        }
        if not settings["server"]:
            raise ValueError("请填写 SMTP 服务器。")
        if not settings["user"]:
            raise ValueError("请填写发件邮箱。")
        if not settings["password"]:
            raise ValueError("请填写邮箱密码或授权码。")
        return settings

    def test_smtp_login(self):
        try:
            settings = self.smtp_settings()
            with open_smtp_connection(settings["server"], settings["port"], settings["security"]) as smtp:
                smtp.login(settings["user"], settings["password"])
        except Exception as exc:
            messagebox.showerror("SMTP 登录失败", str(exc))
            return
        messagebox.showinfo("SMTP 登录成功", "263 邮箱 SMTP 登录成功，可以直接发送。")

    def start_sending(self):
        if self.worker and self.worker.is_alive():
            messagebox.showinfo("正在运行", "批量生成任务正在运行。")
            return
        if not self.rows:
            self.load_file()
        contacts = self.valid_contacts()
        if not contacts:
            messagebox.showwarning("没有已选邮箱", "请先在客户列表中选择要发送的有效邮箱。")
            return
        send_mode = self.send_mode.get()
        smtp_settings = None
        if send_mode == "SMTP直接发送":
            try:
                smtp_settings = self.smtp_settings()
            except ValueError as exc:
                messagebox.showwarning("SMTP 设置不完整", str(exc))
                return
            confirm_text = (
                f"将通过 263 SMTP 直接发送 {len(contacts)} 封邮件。\n\n"
                "这会真正发出邮件，不会打开 Foxmail 草稿窗口。请先确认收件人、主题、正文和签名。"
            )
        else:
            confirm_text = (
                f"将为 {len(contacts)} 个有效邮箱逐封打开邮件编辑窗口，并自动粘贴带格式正文。\n\n"
                "请确认 Foxmail 已设为 Windows 默认邮件客户端。生成过程中不要切换窗口，以免粘贴到其他地方。\n\n"
                "如果你的电脑打开 Foxmail 较慢，可以把“粘贴等待秒”调大一些。"
            )
        if not messagebox.askyesno("确认发送/生成邮件", confirm_text):
            return
        try:
            delay = max(0.5, float(self.delay_seconds.get()))
        except ValueError:
            delay = 2.0
            self.delay_seconds.set("2")
        try:
            paste_wait = max(0.8, float(self.paste_wait_seconds.get()))
        except ValueError:
            paste_wait = 2.5
            self.paste_wait_seconds.set("2.5")
        subject_template = self.subject.get()
        salutation_template = self.salutation.get().strip()
        body_content = self.body.get("1.0", END).strip()
        body_html_content = self.body_text_to_html()
        inline_images_html = inline_images_to_html(self.inline_image_paths)
        if inline_images_html:
            body_html_content = body_html_content + inline_images_html
        signature_content = self.signature.get("1.0", END).strip()
        signature_html_content = self.current_signature_html(signature_content)
        attachment_paths = list(self.attachment_paths)
        self.stop_requested = False
        self.worker = threading.Thread(
            target=self.send_worker,
            args=(
                contacts,
                delay,
                paste_wait,
                subject_template,
                salutation_template,
                body_content,
                body_html_content,
                signature_content,
                signature_html_content,
                send_mode,
                smtp_settings,
                attachment_paths,
            ),
            daemon=True,
        )
        self.worker.start()

    def send_worker(
        self,
        contacts,
        delay,
        paste_wait,
        subject_template,
        salutation_template,
        body_content,
        body_html_content,
        signature_content,
        signature_html_content,
        send_mode,
        smtp_settings,
        attachment_paths,
    ):
        total = len(contacts)
        smtp = None
        if send_mode == "SMTP直接发送":
            try:
                smtp = open_smtp_connection(smtp_settings["server"], smtp_settings["port"], smtp_settings["security"])
                smtp.login(smtp_settings["user"], smtp_settings["password"])
                self.log("SMTP 登录成功，开始直接发送。")
            except Exception as exc:
                self.log(f"SMTP 登录失败：{exc}")
                return
        for index, (row, email, name) in enumerate(contacts, start=1):
            if self.stop_requested:
                self.log("已停止。")
                if smtp:
                    smtp.quit()
                return
            subject = render_template(subject_template, row, email, name)
            plain_body = self.build_body(row, email, name, salutation_template, body_content, signature_content)
            html_body = self.build_html_body(row, email, name, salutation_template, body_html_content, signature_html_content)
            if send_mode == "SMTP直接发送":
                try:
                    message = build_smtp_message(
                        smtp_settings["user"],
                        smtp_settings["sender_name"],
                        email,
                        subject,
                        plain_body,
                        html_body,
                        attachment_paths,
                    )
                    smtp.send_message(message)
                    self.log(f"已发送 {index}/{total}：{email}")
                except Exception as exc:
                    self.log(f"发送失败 {index}/{total}：{email}；{exc}")
                time.sleep(delay)
                continue
            copied = set_windows_clipboard(html_body, plain_body)
            url = build_mailto(email, subject)
            try:
                os.startfile(url)
            except Exception:
                webbrowser.open(url)
            if copied:
                paste_into_compose_window(subject, paste_wait)
                self.log(f"已生成并尝试粘贴 {index}/{total}：{email}")
            else:
                self.log(f"已生成 {index}/{total}：{email}；请手动粘贴正文")
            time.sleep(delay)
        if smtp:
            try:
                smtp.quit()
            except Exception:
                pass
            self.log("SMTP 发送任务完成。")
        else:
            self.log("全部邮件窗口已生成。请在 Foxmail 中检查并发送。")

    def stop_sending(self):
        self.stop_requested = True

    def build_body(self, row, email, name, salutation_template=None, body_content=None, signature_content=None):
        if salutation_template is None:
            salutation_template = self.salutation.get().strip()
        if body_content is None:
            body_content = self.body.get("1.0", END).strip()
        if signature_content is None:
            signature_content = self.signature.get("1.0", END).strip()
        salutation = render_template(salutation_template, row, email, name)
        content = body_content.strip()
        parts = [salutation]
        if content:
            parts.append(content)
        if signature_content:
            parts.append(signature_content)
        return "\n\n".join(parts)


def main():
    root = Tk()
    app = BulkMailerApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
