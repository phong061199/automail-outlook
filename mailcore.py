"""Logic dùng chung (không phụ thuộc GUI/Outlook): đọc Excel, tạo dữ liệu, render template."""
import os
import re
import html
import unicodedata
import pandas as pd

# ---------------------------------------------------------------- Cột Excel
def norm(s):
    """'Full name' / 'Họ và tên' / 'PASS ' -> 'fullname' / 'hovaten' / 'pass'."""
    s = str(s).replace("đ", "d").replace("Đ", "D")
    s = unicodedata.normalize("NFD", s)
    s = "".join(c for c in s if unicodedata.category(c) != "Mn")
    return re.sub(r"[^a-z0-9]", "", s.lower())


ALIASES = {
    "Email": {"email", "mail", "emailaddress", "emailcongvu", "diachiemail"},
    "Full_name": {"fullname", "name", "hovaten", "hoten"},
    "Preferred_name": {"preferredname", "tenthuonggoi", "nickname"},
    "Title": {"title", "danhxung"},
    "Staff ID": {"staffid", "id", "manv", "employeeid", "staffcode"},
    "PASS": {"pass", "password", "matkhau", "matkhautamthoi", "pwd"},
    "Printer_code": {"printercode", "printcode", "mainin"},
}
CORE_KEYS = list(ALIASES.keys())


def canonical(header):
    n = norm(header)
    for canon, names in ALIASES.items():
        if n in names:
            return canon
    return None


def clean(v):
    if v is None:
        return ""
    try:
        if pd.isna(v):
            return ""
    except (TypeError, ValueError):
        pass
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return str(v).replace("\xa0", " ").strip()


def sheet_names(path):
    return pd.ExcelFile(path).sheet_names


def finalize_person(p, title_case=True):
    p = dict(p)
    for k in CORE_KEYS:
        p[k] = clean(p.get(k, ""))
    if title_case:
        for k in ("Full_name", "Preferred_name"):
            if p[k] and p[k].isupper():
                p[k] = p[k].title()
    if not p["Preferred_name"]:
        p["Preferred_name"] = p["Full_name"]
    p["Fullname"] = p["Full_name"]  # tương thích placeholder cũ {Fullname}
    email = p["Email"]
    p["Username"] = email.split("@")[0] if "@" in email else email
    sid = p["Staff ID"].upper()
    if sid.startswith("EVP"):
        p["Campus"], p["Trường"] = "EMASI Van Phuc", "EMASI Vạn Phúc"
    elif sid.startswith("ENL"):
        p["Campus"], p["Trường"] = "EMASI Nam Long", "EMASI Nam Long"
    else:
        p["Campus"] = p["Trường"] = "Unknown"
    return p


def load_people(path, sheet=None, title_case=True):
    """Đọc Excel: tự tìm dòng tiêu đề (dòng chứa cột Email), bỏ qua dòng/cột trống phía trên.
    Trả về (list[dict], thông tin)."""
    raw = pd.read_excel(path, sheet_name=sheet if sheet is not None else 0,
                        header=None, dtype=object)
    header_idx = None
    for i in range(min(len(raw), 30)):
        if any(canonical(c) == "Email" for c in raw.iloc[i].tolist() if clean(c)):
            header_idx = i
            break
    if header_idx is None:
        seen = [clean(c) for c in raw.iloc[:10].values.flatten().tolist() if clean(c)][:15]
        raise ValueError("Không tìm thấy cột Email (Email / Mail / Email công vụ...) "
                         "trong 30 dòng đầu của sheet.\nCác ô đọc được: " + ", ".join(seen))

    headers = [clean(c) for c in raw.iloc[header_idx].tolist()]
    people, skipped = [], 0
    for i in range(header_idx + 1, len(raw)):
        row = raw.iloc[i].tolist()
        p, used = {}, set()
        for h, v in zip(headers, row):
            if not h:
                continue
            canon = canonical(h)
            val = clean(v)
            if canon and canon not in used:
                p[canon] = val
                used.add(canon)
            else:
                p[h.replace(" ", "_")] = val   # cột phụ: {Position}, {Department}, {Reporting_Line}...
                p.setdefault(h, val)
        if not clean(p.get("Email")):
            skipped += 1
            continue
        people.append(finalize_person(p, title_case))
    return people, {"header_row": header_idx + 1, "headers": [h for h in headers if h], "skipped": skipped}


# ---------------------------------------------------------------- Template
PLACEHOLDER = re.compile(r"\{([^{}\n]+)\}")


def render_template(html_text, data):
    """Thay {Key} bằng giá trị (đã escape HTML — mật khẩu có & < > vẫn hiển thị đúng)."""
    def sub(m):
        k = m.group(1)
        return html.escape(str(data[k])) if k in data else m.group(0)
    return PLACEHOLDER.sub(sub, html_text)


def render_text(text, data):
    return PLACEHOLDER.sub(lambda m: str(data.get(m.group(1), m.group(0))), text)


def find_placeholders(html_text):
    body = re.sub(r"<style.*?</style>", "", html_text, flags=re.S | re.I)
    out = []
    for k in PLACEHOLDER.findall(body):
        if k not in out:
            out.append(k)
    return out


def missing_fields(html_text, data):
    return [k for k in find_placeholders(html_text)
            if k not in data or data[k] in ("", "Unknown")]


TEMPLATE_RULES = [
    # (từ khóa trong tên file, nhãn hiển thị, tiêu đề email)
    ("doimatkhau", "Đổi mật khẩu Office 365",
     "Hướng dẫn đổi mật khẩu Office 365 / How to Change Your Office 365 Password"),
    ("ina3", "Hướng dẫn in A3",
     "Hướng dẫn in trên máy in A3 / How to Print on the A3 Printer"),
    ("ketnoiwifi", "Kết nối WiFi nhân viên",
     "Hướng dẫn kết nối WiFi nhân viên / Staff WiFi Connection Guide"),
    ("mayin", "Hướng dẫn máy in mới",
     "Hướng dẫn sử dụng máy in mới / New Printing System Guide"),
    ("orientation", "IT Orientation Summary",
     "IT Orientation Summary / Tóm tắt buổi giới thiệu IT"),
    ("isams", "iSAMS Welcome (tài khoản mới)",
     "Welcome to {Campus} - iSAMS Account Information for {Preferred_name}"),
]


def _isams_guides(dirs):
    found = []
    for d in dirs:
        if os.path.isdir(d):
            for f in os.listdir(d):
                lf = f.lower()
                if lf.endswith(".pdf") and "isams" in lf and "guide" in lf:
                    found.append(os.path.join(d, f))
    return found[:1]


def discover_templates(base_dir):
    dirs = [os.path.join(base_dir, "templates"), base_dir]
    seen, result = set(), []
    for d in dirs:
        if not os.path.isdir(d):
            continue
        for f in sorted(os.listdir(d)):
            if not f.lower().endswith(".html") or f.lower() in seen:
                continue
            seen.add(f.lower())
            lf = f.lower().replace("_", "").replace("-", "")
            label, subject, attach = os.path.splitext(f)[0], os.path.splitext(f)[0].replace("_", " "), []
            if lf.startswith("template") or "isams" in lf:
                rule = TEMPLATE_RULES[-1]
                label, subject = rule[1], rule[2]
                attach = _isams_guides(dirs)
            else:
                for kw, lb, sj in TEMPLATE_RULES[:-1]:
                    if kw in lf:
                        label, subject = lb, sj
                        break
            result.append({"label": label, "path": os.path.join(d, f),
                           "subject": subject, "attachments": attach})
    return result


def preview_html(rendered):
    """tkhtmlview không hiểu CSS class / ảnh base64 → đổi sang dạng nó hiểu (chỉ để xem trước)."""
    h = re.sub(r"<head>.*?</head>", "", rendered, flags=re.S | re.I)
    h = re.sub(r"<img[^>]*>", "<i>[hình minh họa]</i>", h, flags=re.I)
    h = re.sub(r'<p class="section-title">(.*?)</p>', r"<p><b>\1</b></p>", h, flags=re.S)
    h = h.replace('class="vi-bold"', 'style="color:#0070C0"').replace('class="vi"', 'style="color:#0070C0"')
    return h
