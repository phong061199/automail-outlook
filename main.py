import customtkinter as ctk
import tkinter as tk
import base64
import io
import os
import sys
import csv
import tempfile
import webbrowser
from datetime import datetime
from tkinter import filedialog
import tkinter.messagebox as messagebox
import pandas as pd
from PIL import Image, ImageTk
from tkinterweb import HtmlFrame

from outlook_mailer import send_outlook_email
from mailcore import (load_people, sheet_names, discover_templates,
                      render_template, render_text, missing_fields)
from logo_data import LOGO_B64

# ------------------------------------------------------------------ Giao diện
# Màu dạng (sáng, tối) -> tự đổi theo chế độ Sáng / Tối
BG = ("#eef0f6", "#16181f")
CARD = ("#ffffff", "#22252e")
BORDER = ("#d5d9e3", "#363a46")
ROW = ("#f6f7fb", "#2a2d37")
TEXT = ("#1f2937", "#e5e7eb")
MUTED = ("#6b7280", "#9ca3af")

THEMES = {
    "Sáng": {
        "mode": "Light", "icon": "○",
        "accent": "#2563eb", "hover": "#1d4ed8", "soft": ("#e8f0ff", "#2a3350"),
        "bg": BG, "card": CARD, "border": BORDER, "row": ROW,
        "green": "#1f9d4c", "green_h": "#17803d",
        "header": ("#1b2236", "#1b2236"), "hbtn": "#1b2236", "hbtn_h": "#2a3350",
    },
    "Tối": {
        "mode": "Dark", "icon": "☾",
        "accent": "#2563eb", "hover": "#1d4ed8", "soft": ("#e8f0ff", "#2a3350"),
        "bg": BG, "card": CARD, "border": BORDER, "row": ROW,
        "green": "#1f9d4c", "green_h": "#17803d",
        "header": ("#1b2236", "#1b2236"), "hbtn": "#1b2236", "hbtn_h": "#2a3350",
    },
    "Hiện đại": {   # tím -> xanh, nền tím nhạt
        "mode": "Light", "icon": "✦",
        "accent": "#7c3aed", "hover": "#6d28d9", "soft": ("#efe9ff", "#efe9ff"),
        "bg": "#ece9fb", "card": "#ffffff", "border": "#d8d2f3", "row": "#f4f1ff",
        "green": "#10b981", "green_h": "#059669",
        "header": ("#5b2bb3", "#2b67ea"), "hbtn": "#262a40", "hbtn_h": "#383d5c",
    },
}
RED, RED_H = "#dc3545", "#c82333"
AMBER, AMBER_H = "#F2A600", "#C28500"
GRAY, GRAY_H = "#6c757d", "#5a6268"
OK_GREEN = "#1f9d4c"

ctk.set_appearance_mode("Light")
ctk.set_default_color_theme("blue")

EMPTY_HTML = "<h3 style='text-align:center; color:#888; font-family:sans-serif'>Nhập danh sách từ Excel để xem trước email</h3>"

# Logo nhúng sẵn trong code -> file .exe tự chứa, không cần thư mục assets
LOGO_IMG = Image.open(io.BytesIO(base64.b64decode("".join(LOGO_B64.split())))).convert("RGBA")


def user_text(d):
    return f"{d['Full_name'] or d['Email']}\n{d['Email']}"


def hex_rgb(h):
    h = h.lstrip("#")
    return tuple(int(h[i:i + 2], 16) for i in (0, 2, 4))


class Header(tk.Canvas):
    """Thanh tiêu đề: logo + tên + 3 nút đổi giao diện, nền màu đơn hoặc gradient."""
    H = 72

    def __init__(self, master, on_theme):
        super().__init__(master, height=self.H, highlightthickness=0, bd=0, bg="#1b2236")
        self.colors = ("#1b2236", "#1b2236")
        self._bg_photo = None
        self._w = 0

        self.logo_photo = ImageTk.PhotoImage(LOGO_IMG.resize((52, 52), Image.LANCZOS))
        self.create_image(20, self.H // 2, image=self.logo_photo, anchor="w", tags="fg")
        tx = 20 + 52 + 14
        self.create_text(tx, 27, text="PHẦN MỀM GỬI MAIL HÀNG LOẠT", anchor="w", fill="white",
                         font=ctk.CTkFont(size=21, weight="bold"), tags="fg")
        self.create_text(tx, 52, text="EMASI IT - Mail Merge Tool", anchor="w", fill="#c3c9de",
                         font=ctk.CTkFont(size=12, slant="italic"), tags="fg")

        self.theme_btns, self._win = {}, {}
        for n, t in THEMES.items():
            b = ctk.CTkButton(self, text=f"{t['icon']} {n}", width=96, height=28, corner_radius=2,
                              text_color="white", border_width=1, border_color="#8b93a7",
                              fg_color="#1b2236", hover_color="#2a3350",
                              command=lambda n=n: on_theme(n))
            self.theme_btns[n] = b
            self._win[n] = self.create_window(0, self.H // 2, window=b, anchor="e", tags="fg")
        self.bind("<Configure>", self._on_resize)

    def _on_resize(self, e):
        self._w = e.width
        x = e.width - 22
        for n in reversed(list(THEMES)):
            self.coords(self._win[n], x, self.H // 2)
            x -= 104
        self.redraw()

    def set_style(self, colors, btn_fg, btn_hover, active):
        self.colors = colors
        for n, b in self.theme_btns.items():
            b.configure(fg_color=btn_fg, hover_color=btn_hover,
                        border_color="#a98bff" if n == active and colors[0] != colors[1] else
                        ("#4f8cff" if n == active else "#8b93a7"),
                        border_width=2 if n == active else 1)
        self.configure(bg=colors[0])
        self.redraw()

    def redraw(self):
        w = self._w or self.winfo_width()
        if w <= 1:
            return
        self.delete("bg")
        c1, c2 = hex_rgb(self.colors[0]), hex_rgb(self.colors[1])
        if c1 == c2:
            self.create_rectangle(0, 0, w, self.H, fill=self.colors[0], outline="", tags="bg")
        else:
            strip = Image.new("RGB", (w, 1))
            px = strip.load()
            for x in range(w):
                t = x / max(1, w - 1)
                px[x, 0] = tuple(int(a + (b - a) * t) for a, b in zip(c1, c2))
            self._bg_photo = ImageTk.PhotoImage(strip.resize((w, self.H)))
            self.create_image(0, 0, image=self._bg_photo, anchor="nw", tags="bg")
        self.tag_lower("bg")


class Section(ctk.CTkFrame):
    """Khung có tiêu đề đánh số, giống LabelFrame trong ảnh mẫu."""
    def __init__(self, master, title):
        super().__init__(master, fg_color=CARD, border_width=1, border_color=BORDER, corner_radius=4)
        ctk.CTkLabel(self, text=title, text_color=TEXT,
                     font=ctk.CTkFont(size=13, weight="bold")).pack(anchor="w", padx=12, pady=(6, 2))
        self.body = ctk.CTkFrame(self, fg_color="transparent")
        self.body.pack(fill="x", padx=12, pady=(0, 10))


class SheetDialog(ctk.CTkToplevel):
    """Hộp chọn sheet khi file Excel có nhiều sheet."""
    def __init__(self, master, sheets, default):
        super().__init__(master)
        self.title("Chọn sheet")
        self.geometry("320x160")
        self.result = None
        self.var = ctk.StringVar(value=default)
        ctk.CTkLabel(self, text="File có nhiều sheet, chọn sheet cần nhập:").pack(pady=(20, 8))
        ctk.CTkComboBox(self, values=sheets, variable=self.var, width=240).pack()
        ctk.CTkButton(self, text="OK", command=self.ok).pack(pady=18)
        self.transient(master)
        self.after(100, self.grab_set)

    def ok(self):
        self.result = self.var.get()
        self.destroy()


class UserRow(ctk.CTkFrame):
    def __init__(self, master, user_data, delete_callback, select_callback, fg_color=ROW, **kwargs):
        super().__init__(master, fg_color=fg_color, corner_radius=4, **kwargs)
        self.user_data = user_data
        self.check_var = ctk.BooleanVar(value=True)
        self.chk = ctk.CTkCheckBox(self, text="", variable=self.check_var, width=26)
        self.chk.grid(row=0, column=0, padx=(10, 4), pady=8)

        self.lbl_info = ctk.CTkLabel(self, text=user_text(user_data), font=ctk.CTkFont(size=12),
                                     justify="left", cursor="hand2", text_color=TEXT)
        self.lbl_info.grid(row=0, column=1, padx=5, pady=4, sticky="w")
        self.lbl_info.bind("<Button-1>", lambda e: select_callback(self))  # bấm tên để xem trước người này

        self.lbl_status = ctk.CTkLabel(self, text="Chưa gửi", text_color=AMBER, width=70)
        self.lbl_status.grid(row=0, column=2, padx=5, pady=8, sticky="e")
        ctk.CTkButton(self, text="Xóa", width=40, command=lambda: delete_callback(self),
                      fg_color=RED, hover_color=RED_H).grid(row=0, column=3, padx=8, pady=4)
        self.columnconfigure(1, weight=1)


class App(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.title("EMASI IT - Mail Merge Tool")
        self.geometry("1180x900")
        self.minsize(980, 760)
        self.configure(fg_color=BG)
        self.set_app_icon()

        self.user_rows = []
        self.attachment_paths = []
        self.preview_index = -1
        self.theme_name = "Sáng"
        self.theme = THEMES["Sáng"]
        # các widget đổi màu theo giao diện
        self.accent_btns, self.accent_checks, self.green_btns = [], [], []
        self.card_widgets, self.outline_btns = [], []

        if getattr(sys, "frozen", False):
            self.base_dir = os.path.dirname(sys.executable)
        else:
            self.base_dir = os.path.dirname(os.path.abspath(__file__))
        self.history_path = os.path.join(self.base_dir, "history_sent.csv")

        self.templates = discover_templates(self.base_dir)
        self.tpl_vars = {t["label"]: ctk.BooleanVar(value=True) for t in self.templates}

        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(1, weight=1)

        self.header = Header(self, self.apply_theme)
        self.header.grid(row=0, column=0, sticky="ew")

        # thân: cột trái (nhập liệu + danh sách), cột phải (xem trước full chiều cao)
        main = ctk.CTkFrame(self, fg_color="transparent")
        main.grid(row=1, column=0, sticky="nsew", padx=14, pady=(10, 12))
        main.grid_columnconfigure(0, weight=2, minsize=480)
        main.grid_columnconfigure(1, weight=3, minsize=520)
        main.grid_rowconfigure(0, weight=1)
        self.left_col = ctk.CTkFrame(main, fg_color="transparent")
        self.left_col.grid(row=0, column=0, sticky="nsew", padx=(0, 10))
        self.left_col.grid_columnconfigure(0, weight=1)
        self.left_col.grid_rowconfigure(1, weight=1)
        self.right_col = ctk.CTkFrame(main, fg_color="transparent")
        self.right_col.grid(row=0, column=1, sticky="nsew")
        self.right_col.grid_columnconfigure(0, weight=1)
        self.right_col.grid_rowconfigure(1, weight=1)

        self.create_sections()
        self.create_list()
        self.create_preview()
        self.apply_theme("Sáng")
        self.update_preview()

    # ------------------------------------------------------------ helpers
    def set_app_icon(self):
        """Gắn logo cho cửa sổ + thanh tác vụ từ logo nhúng sẵn (CTk tự đặt icon mặc định sau ~200ms nên đặt lại)."""
        ico = os.path.join(tempfile.gettempdir(), "automailer_logo.ico")
        try:
            LOGO_IMG.save(ico, format="ICO", sizes=[(16, 16), (24, 24), (32, 32), (48, 48), (64, 64), (128, 128), (256, 256)])
        except Exception:
            ico = None

        def apply():
            try:
                if ico:
                    self.iconbitmap(ico)
            except Exception:
                pass
        self.after(300, apply)

    def accent_button(self, master, text, command, **kw):
        b = ctk.CTkButton(master, text=text, command=command, corner_radius=2, **kw)
        self.accent_btns.append(b)
        return b

    def checkbox(self, master, **kw):
        c = ctk.CTkCheckBox(master, text_color=TEXT, **kw)
        self.accent_checks.append(c)
        return c

    def apply_theme(self, name):
        t = THEMES[name]
        self.theme_name, self.theme = name, t
        ctk.set_appearance_mode(t["mode"])
        self.configure(fg_color=t["bg"])
        self.header.set_style(t["header"], t["hbtn"], t["hbtn_h"], name)
        for b in self.accent_btns:
            b.configure(fg_color=t["accent"], hover_color=t["hover"])
        for b in self.green_btns:
            b.configure(fg_color=t["green"], hover_color=t["green_h"])
        for b in self.outline_btns:
            b.configure(border_color=t["accent"], text_color=t["accent"], hover_color=t["soft"])
        for w in self.card_widgets:
            w.configure(fg_color=t["card"], border_color=t["border"])
        for c in self.accent_checks:
            c.configure(fg_color=t["accent"], hover_color=t["hover"])
        for r in self.user_rows:
            r.configure(fg_color=t["row"])
            r.chk.configure(fg_color=t["accent"], hover_color=t["hover"])

    # ------------------------------------------------------------ các khung 1, 2
    def create_sections(self):
        wrap = ctk.CTkFrame(self.left_col, fg_color="transparent")
        wrap.grid(row=0, column=0, sticky="ew")
        wrap.grid_columnconfigure(0, weight=1)

        # 1. Nhập danh sách
        s1 = Section(wrap, "1. Nhập danh sách")
        s1.grid(row=0, column=0, sticky="ew", pady=(0, 8))
        self.card_widgets.append(s1)
        r1 = ctk.CTkFrame(s1.body, fg_color="transparent")
        r1.pack(fill="x")
        self.accent_button(r1, "Nhập từ Excel...", self.import_excel, width=140, height=32).pack(side="left")
        self.accent_button(r1, "Tải File Excel Mẫu...", self.download_template, width=160, height=32).pack(side="left", padx=8)
        self.lbl_import = ctk.CTkLabel(s1.body, text="Chưa nhập danh sách", text_color=TEXT)
        self.lbl_import.pack(anchor="w", pady=(8, 0))
        self.title_case_var = ctk.BooleanVar(value=True)
        self.checkbox(s1.body, text="Đổi tên IN HOA → Viết Hoa Đầu Chữ",
                      variable=self.title_case_var).pack(anchor="w", pady=(10, 2))
        ctk.CTkLabel(s1.body, text="Mẹo: bấm vào tên trong danh sách để xem trước email của người đó.",
                     text_color=MUTED, font=ctk.CTkFont(size=11, slant="italic")).pack(anchor="w")

        # 2. Chọn mẫu email
        s2 = Section(wrap, "2. Chọn mẫu email cần gửi")
        s2.grid(row=1, column=0, sticky="ew", pady=(0, 8))
        self.card_widgets.append(s2)
        ctk.CTkLabel(s2.body, text="Mỗi mẫu được tick = 1 email riêng cho mỗi người",
                     text_color=MUTED, font=ctk.CTkFont(size=11)).pack(anchor="w", pady=(0, 6))
        if not self.templates:
            ctk.CTkLabel(s2.body, text="Không tìm thấy file .html trong thư mục 'templates'",
                         text_color=RED).pack(anchor="w", pady=6)
        grid = ctk.CTkFrame(s2.body, fg_color="transparent")
        grid.pack(fill="x")
        for i, t in enumerate(self.templates):
            self.checkbox(grid, text=t["label"], variable=self.tpl_vars[t["label"]]).grid(
                row=i // 2, column=i % 2, sticky="w", padx=(0, 28), pady=4)
        r2 = ctk.CTkFrame(s2.body, fg_color="transparent")
        r2.pack(fill="x", pady=(8, 0))
        self.accent_button(r2, "Chọn tất cả", lambda: [v.set(True) for v in self.tpl_vars.values()],
                           width=100, height=28).pack(side="left")
        ctk.CTkButton(r2, text="Bỏ chọn", width=90, height=28, corner_radius=2, fg_color=GRAY, hover_color=GRAY_H,
                      command=lambda: [v.set(False) for v in self.tpl_vars.values()]).pack(side="left", padx=8)
        r3 = ctk.CTkFrame(s2.body, fg_color="transparent")
        r3.pack(fill="x", pady=(8, 0))
        ob = ctk.CTkButton(r3, text="Đính kèm thêm...", width=130, height=28, corner_radius=2, fg_color="transparent",
                           border_width=1, command=self.select_attachments)
        ob.pack(side="left")
        self.outline_btns.append(ob)
        self.lbl_attach_count = ctk.CTkLabel(r3, text="Chưa chọn tệp đính kèm nào", text_color=MUTED)
        self.lbl_attach_count.pack(side="left", padx=10)

        # nút hành động
        act = ctk.CTkFrame(wrap, fg_color="transparent")
        act.grid(row=2, column=0, sticky="w", pady=(2, 4))
        g = ctk.CTkButton(act, text="▶  Tạo bản nháp", width=200, height=42, corner_radius=2,
                          font=ctk.CTkFont(weight="bold"), command=lambda: self.process_sending(draft=True))
        g.pack(side="left")
        self.green_btns.append(g)
        ctk.CTkButton(act, text="✉  Gửi trực tiếp", width=200, height=42, corner_radius=2,
                      fg_color=RED, hover_color=RED_H, font=ctk.CTkFont(weight="bold"),
                      command=lambda: self.process_sending(draft=False)).pack(side="left", padx=12)

    # ------------------------------------------------------------ danh sách người nhận
    def create_list(self):
        bottom = ctk.CTkFrame(self.left_col, fg_color="transparent")
        bottom.grid(row=1, column=0, sticky="nsew")
        bottom.grid_columnconfigure(0, weight=1)
        bottom.grid_rowconfigure(1, weight=1)

        lh = ctk.CTkFrame(bottom, fg_color="transparent")
        lh.grid(row=0, column=0, sticky="ew", pady=(0, 4))
        self.lbl_count = ctk.CTkLabel(lh, text="Người nhận (0)", text_color=TEXT,
                                      font=ctk.CTkFont(size=13, weight="bold"))
        self.lbl_count.pack(side="left")
        ctk.CTkButton(lh, text="Xóa hết", width=60, height=26, corner_radius=2, command=self.clear_all,
                      fg_color=RED, hover_color=RED_H).pack(side="right", padx=2)
        ctk.CTkButton(lh, text="Bỏ chọn", width=65, height=26, corner_radius=2, command=self.deselect_all,
                      fg_color=GRAY, hover_color=GRAY_H).pack(side="right", padx=2)
        self.accent_button(lh, "Tất cả", self.select_all, width=55, height=26).pack(side="right", padx=2)

        self.scroll_list = ctk.CTkScrollableFrame(bottom, fg_color=CARD, border_width=1, border_color=BORDER,
                                                  corner_radius=2)
        self.scroll_list.grid(row=1, column=0, sticky="nsew")
        self.card_widgets.append(self.scroll_list)

    # ------------------------------------------------------------ cột phải: xem trước full chiều cao
    def create_preview(self):
        rh = ctk.CTkFrame(self.right_col, fg_color="transparent")
        rh.grid(row=0, column=0, sticky="ew", pady=(0, 4))
        self.accent_button(rh, "<", self.preview_prev, width=34, height=26).pack(side="left")
        self.lbl_preview_title = ctk.CTkLabel(rh, text="Xem trước email (0/0)", text_color=TEXT,
                                              font=ctk.CTkFont(size=13, weight="bold"))
        self.lbl_preview_title.pack(side="left", expand=True)
        self.accent_button(rh, ">", self.preview_next, width=34, height=26).pack(side="right")

        right = ctk.CTkFrame(self.right_col, fg_color=CARD, border_width=1, border_color=BORDER, corner_radius=2)
        right.grid(row=1, column=0, sticky="nsew")
        right.grid_rowconfigure(1, weight=1)
        right.grid_columnconfigure(0, weight=1)
        self.card_widgets.append(right)

        sub = ctk.CTkFrame(right, fg_color="transparent")
        sub.grid(row=0, column=0, sticky="ew", padx=8, pady=6)
        labels = [t["label"] for t in self.templates] or [""]
        self.preview_tpl_var = ctk.StringVar(value=labels[0])
        ctk.CTkComboBox(sub, values=labels, variable=self.preview_tpl_var, width=230, corner_radius=2,
                        command=lambda _=None: self.update_preview()).pack(side="left")
        ctk.CTkButton(sub, text="Xem trong Outlook", width=125, height=28, corner_radius=2, fg_color=AMBER,
                      hover_color=AMBER_H, command=self.preview_in_outlook).pack(side="right", padx=(6, 0))
        ctk.CTkButton(sub, text="Mở bằng trình duyệt", width=130, height=28, corner_radius=2, fg_color=GRAY,
                      hover_color=GRAY_H, command=self.preview_in_browser).pack(side="right")

        container = ctk.CTkFrame(right, fg_color="white", corner_radius=0)
        container.grid(row=1, column=0, sticky="nsew", padx=6, pady=(0, 6))
        self.web = HtmlFrame(container, messages_enabled=False)
        self.web.pack(fill="both", expand=True, padx=1, pady=1)

    # ------------------------------------------------------------ xem trước
    def preview_template(self):
        return next((t for t in self.templates if t["label"] == self.preview_tpl_var.get()), None)

    def current_rendered(self):
        tpl, row = self.preview_template(), self.current_row()
        if not tpl or not row:
            return None
        with open(tpl["path"], "r", encoding="utf-8") as f:
            return render_template(f.read(), row.user_data)

    def current_row(self):
        if 0 <= self.preview_index < len(self.user_rows):
            return self.user_rows[self.preview_index]
        return None

    def update_preview(self):
        total = len(self.user_rows)
        self.lbl_count.configure(text=f"Người nhận ({total})")
        if total == 0:
            self.lbl_preview_title.configure(text="Xem trước email (0/0)")
            self.lbl_import.configure(text="Chưa nhập danh sách")
            self.web.load_html(EMPTY_HTML)
            self.preview_index = -1
            return
        self.lbl_import.configure(text=f"Đã nhập {total} người")
        self.preview_index = max(0, min(self.preview_index, total - 1))
        d = self.user_rows[self.preview_index].user_data
        self.lbl_preview_title.configure(text=f"Xem trước ({self.preview_index + 1}/{total}): {d['Full_name'] or d['Email']}")
        html = self.current_rendered()
        if html:
            self.web.load_html(html)

    def preview_prev(self):
        if self.preview_index > 0:
            self.preview_index -= 1
            self.update_preview()

    def preview_next(self):
        if self.preview_index < len(self.user_rows) - 1:
            self.preview_index += 1
            self.update_preview()

    def select_row(self, row):
        self.preview_index = self.user_rows.index(row)
        self.update_preview()

    def preview_in_browser(self):
        html = self.current_rendered()
        if not html:
            messagebox.showwarning("Chú ý", "Chưa có người nhận nào để xem trước.")
            return
        path = os.path.join(tempfile.gettempdir(), "automailer_preview.html")
        with open(path, "w", encoding="utf-8") as f:
            f.write(html)
        webbrowser.open("file:///" + path.replace("\\", "/"))

    def preview_in_outlook(self):
        """Mở đúng bản nháp Outlook của người đang xem (giống hệt khi gửi, gồm cả chữ ký)."""
        tpl, row = self.preview_template(), self.current_row()
        if not tpl or not row:
            messagebox.showwarning("Chú ý", "Chưa có người nhận nào để xem trước.")
            return
        ok, msg = send_outlook_email(row.user_data["Email"], "", render_text(tpl["subject"], row.user_data),
                                     row.user_data, tpl["path"], self.attachment_paths + tpl["attachments"],
                                     draft_only=True, display=True)
        if not ok:
            messagebox.showerror("Lỗi", msg)

    # ------------------------------------------------------------ danh sách
    def select_attachments(self):
        files = filedialog.askopenfilenames(title="Chọn file đính kèm")
        self.attachment_paths = list(files)
        if files:
            self.lbl_attach_count.configure(text=f"Đã chọn {len(files)} file (đính kèm vào mọi email)", text_color=OK_GREEN)
        else:
            self.lbl_attach_count.configure(text="Chưa chọn tệp đính kèm nào", text_color=MUTED)

    def add_user_to_list(self, user_dict):
        row = UserRow(self.scroll_list, user_dict, self.delete_row, self.select_row, fg_color=self.theme["row"])
        row.chk.configure(fg_color=self.theme["accent"], hover_color=self.theme["hover"])
        row.pack(fill="x", pady=2)
        self.user_rows.append(row)
        if len(self.user_rows) == 1:
            self.preview_index = 0

    def delete_row(self, row):
        if row in self.user_rows:
            self.user_rows.remove(row)
        row.pack_forget()
        row.destroy()
        self.update_preview()

    def clear_all(self):
        if self.user_rows and messagebox.askyesno("Xóa hết", "Xóa toàn bộ danh sách người nhận?"):
            for r in list(self.user_rows):
                r.pack_forget()
                r.destroy()
            self.user_rows.clear()
            self.update_preview()

    def select_all(self):
        for r in self.user_rows:
            r.check_var.set(True)

    def deselect_all(self):
        for r in self.user_rows:
            r.check_var.set(False)

    # ------------------------------------------------------------ excel
    def download_template(self):
        filepath = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Excel files", "*.xlsx")],
                                                initialfile="Template_MailMerge.xlsx", title="Lưu File Mẫu")
        if not filepath:
            return
        try:
            df = pd.DataFrame(columns=["ID", "Full name", "Email", "PASS", "Printer code"])
            df.loc[0] = ["ENL00001", "Nguyen Van A", "a.nguyen@emasi.edu.vn", "Emasi@2026", "200001"]
            df.loc[1] = ["ENL00002", "Tran Thi B", "b.tran@emasi.edu.vn", "Emasi@2026", "200002"]
            df.to_excel(filepath, index=False)
            messagebox.showinfo("Thành công", f"Đã lưu file mẫu tại:\n{filepath}")
        except Exception as e:
            messagebox.showerror("Lỗi", f"Không thể lưu file Excel:\n{e}")

    def import_excel(self):
        filepath = filedialog.askopenfilename(filetypes=[("Excel files", "*.xlsx *.xls")])
        if not filepath:
            return
        try:
            sheets = sheet_names(filepath)
            sheet = sheets[0]
            if len(sheets) > 1:
                default = next((s for s in sheets if s.lower() == "sendlist"), sheets[0])
                dlg = SheetDialog(self, sheets, default)
                self.wait_window(dlg)
                if dlg.result is None:
                    return
                sheet = dlg.result

            people, info = load_people(filepath, sheet, self.title_case_var.get())
            existing = {r.user_data["Email"].lower() for r in self.user_rows}
            count = dup = 0
            for p in people:
                if p["Email"].lower() in existing:
                    dup += 1
                    continue
                existing.add(p["Email"].lower())
                self.add_user_to_list(p)
                count += 1
            self.update_preview()
            msg = f"Đã nhập {count} người từ sheet '{sheet}' (tiêu đề ở dòng {info['header_row']})."
            if dup:
                msg += f"\nBỏ qua {dup} email trùng."
            if info["skipped"]:
                msg += f"\nBỏ qua {info['skipped']} dòng không có Email."
            msg += "\nCột đọc được: " + ", ".join(info["headers"])
            messagebox.showinfo("Thành công", msg)
        except Exception as e:
            messagebox.showerror("Lỗi", f"Không thể đọc Excel:\n{e}")

    # ------------------------------------------------------------ gửi
    def save_history(self, user_data, status):
        new = not os.path.exists(self.history_path)
        with open(self.history_path, "a", newline="", encoding="utf-8") as f:
            w = csv.writer(f)
            if new:
                w.writerow(["Time", "Email", "Fullname", "Staff ID", "Status"])
            w.writerow([datetime.now().strftime("%Y-%m-%d %H:%M:%S"), user_data["Email"],
                        user_data["Full_name"], user_data["Staff ID"], status])

    def process_sending(self, draft=True):
        rows = [r for r in self.user_rows if r.check_var.get()]
        tpls = [t for t in self.templates if self.tpl_vars[t["label"]].get()]
        if not rows:
            messagebox.showwarning("Chú ý", "Vui lòng tick chọn ít nhất 1 người trong danh sách!")
            return
        if not tpls:
            messagebox.showwarning("Chú ý", "Vui lòng tick chọn ít nhất 1 mẫu email để gửi!")
            return

        # kiểm tra thiếu dữ liệu cho từng mẫu
        problems = []
        for t in tpls:
            with open(t["path"], "r", encoding="utf-8") as f:
                html = f.read()
            for r in rows:
                miss = missing_fields(html, r.user_data)
                if miss:
                    problems.append(f"• {t['label']} – {r.user_data['Email']}: thiếu {', '.join(miss)}")
        if problems:
            shown = "\n".join(problems[:12]) + (f"\n... và {len(problems) - 12} dòng khác" if len(problems) > 12 else "")
            if not messagebox.askyesno("Thiếu dữ liệu", f"Một số ô dữ liệu đang trống:\n\n{shown}\n\nVẫn tiếp tục?"):
                return

        total = len(rows) * len(tpls)
        what = "tạo bản nháp" if draft else "GỬI TRỰC TIẾP"
        if not messagebox.askyesno("Xác nhận", f"{len(rows)} người × {len(tpls)} mẫu = {total} email.\nBắt đầu {what}?"):
            return

        show_drafts = draft and total <= 3  # nhiều email thì chỉ lưu vào Drafts, không bật cửa sổ từng cái
        ok_count = 0
        for row in rows:
            data = row.user_data
            ok_row = 0
            for t in tpls:
                attachments = list(t["attachments"]) + [p for p in self.attachment_paths if p not in t["attachments"]]
                tpl_name = os.path.basename(t["path"])
                success, msg = send_outlook_email(
                    to_email=data["Email"], cc_email="", subject=render_text(t["subject"], data),
                    data_dict=data, template_path=t["path"], attachment_paths=attachments,
                    draft_only=draft, display=show_drafts)
                if success:
                    self.save_history(data, f"{'DRAFT' if draft else 'SENT'} | {tpl_name}")
                    ok_row += 1
                    ok_count += 1
                else:
                    self.save_history(data, f"ERROR | {tpl_name} | {msg}")
            done = "Đã Nháp" if draft else "Đã Gửi"
            if ok_row == len(tpls):
                row.lbl_status.configure(text=f"{done} {ok_row}/{len(tpls)}", text_color=OK_GREEN)
            else:
                row.lbl_status.configure(text=f"Lỗi {ok_row}/{len(tpls)}", text_color=RED)
            self.update_idletasks()

        where = "Các bản nháp nằm trong thư mục Drafts của Outlook.\n" if (draft and not show_drafts) else ""
        messagebox.showinfo("Hoàn tất", f"Đã xử lý {ok_count}/{total} email.\n{where}Lịch sử lưu tại: {self.history_path}")


if __name__ == "__main__":
    app = App()
    app.mainloop()
