"""โปรแกรมดึงข้อมูลจาก PDF ใดก็ได้ ด้วยการกวาดพื้นที่เอง -> ตรวจสอบ/แก้ไข -> Export Excel   (V6)

ซ้าย : ภาพหน้า PDF + โหมด "กวาดพื้นที่" ลากเมาส์ครอบข้อความ เพื่อเพิ่มเป็นช่องข้อมูล (ทุกช่องกำหนดเอง)
ขวา  : ตารางข้อมูลทุกหน้า + ช่องข้อมูล (ตั้งหัวข้อ/แก้ค่า/ลบ/บันทึกตัวกรอง)
ตัวกรองที่บันทึกไว้เก็บในเครื่อง (filters.json) และใช้กับ PDF ครั้งต่อไปอัตโนมัติ
"""
import json
import os
import queue
import subprocess
import sys
import threading
import tkinter as tk
import tkinter.font as tkfont
import uuid
from datetime import datetime
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

from PIL import Image, ImageTk

import receipt_core as core

try:
    from tkinterdnd2 import DND_FILES, TkinterDnD
    Root = TkinterDnD.Tk
    HAS_DND = True
except Exception:  # ไม่มี/โหลด tkinterdnd2 ไม่ได้ -> ใช้ปุ่มเปิดไฟล์แทน
    Root = tk.Tk
    HAS_DND = False

APP_VERSION = "V6"
FONT = "Tahoma" if sys.platform.startswith("win") else "Helvetica"
PREVIEW_DPI = 110          # ความละเอียดภาพตัวอย่างฝั่งซ้าย (OCR ใช้ 200 dpi แยกต่างหาก)
CUSTOM_COLORS = ["#d81b60", "#00897b", "#5e35b1", "#6d4c41", "#546e7a", "#c0ca33", "#039be5", "#f4511e"]
# สีพื้นแถว (สลับสีคู่/คี่) และแถบสีตอนเอาเมาส์ชี้
ROW_BG = {"normal": ("#ffffff", "#f5f8fc"), "warn": ("#fff7e0", "#fdf0c8"),
          "edited": ("#e9f7ef", "#dcf1e4"), "pending": ("#ffffff", "#f7f7f9")}
HOVER_BG = "#dbe8fd"
# โทนสีของแอป: พื้นเทาอ่อน + การ์ดขาว + น้ำเงินเป็นสีหลัก
C = {"bg": "#eef1f6", "card": "#ffffff", "border": "#dde3ec", "text": "#1f2937", "muted": "#6b7280",
     "header": "#1e3a5f", "step": "#9fc3ff", "primary": "#2563eb", "primary_dark": "#1d4ed8",
     "success": "#16a34a", "success_dark": "#15803d", "danger": "#c62828", "danger_bg": "#fdecec",
     "danger_hover": "#f9d4d4", "btn": "#f1f4f9", "btn_hover": "#e3e9f2", "disabled": "#a3aab8",
     "track": "#e5e9f0", "head_bg": "#eaf0f8", "canvas": "#dfe4ec", "draw": "#c2410c", "draw_bg": "#fff1e6",
     "draw_hover": "#ffe1cc"}
SELECT_ROW_BG = C["primary"]
UI = 10 if sys.platform.startswith("win") else 12      # ขนาดฟอนต์ส่วนควบคุม (mac แสดงเล็กกว่า จึงใหญ่ขึ้น)
FONT_CHOICES = ["Leelawadee UI", "Sukhumvit Set", "Thonburi", "Tahoma", "Segoe UI", "Helvetica"]
FONT_MIN, FONT_MAX = 8, 22
KIND_LABEL = dict(core.KINDS)                 # ชนิดข้อมูลของช่อง -> ชื่อที่แสดง
KIND_BY_LABEL = {v: k for k, v in core.KINDS}
MIN_DRAG = 8               # ลากสั้นกว่านี้ (พิกเซล) ถือว่าคลิก ไม่สร้างช่อง
DATA_DIR = Path(os.environ.get("APPDATA") or Path.home()) / "ReceiptOCR"
SETTINGS = DATA_DIR / "settings.json"
FILTERS = DATA_DIR / "filters.json"      # ตัวกรอง (ช่องที่กำหนดเอง) ที่บันทึกไว้ในเครื่อง
PLACEHOLDER = "ลากไฟล์ PDF มาวางที่นี่\nหรือกดปุ่ม \"เปิด PDF\"" if HAS_DND else "กดปุ่ม \"เปิด PDF\" เพื่อเริ่ม"


def _open(path, select=False):
    """เปิดไฟล์ด้วยโปรแกรมที่ตั้งไว้ (Excel) ; select=True เปิด Explorer และเลือกไฟล์นั้นให้"""
    path = os.path.normpath(os.path.abspath(path))
    if sys.platform.startswith("win"):
        if select:
            subprocess.Popen(f'explorer /select,"{path}"')
        else:
            os.startfile(path)  # noqa
    elif sys.platform == "darwin":
        subprocess.run(["open", "-R", path] if select else ["open", path])
    else:
        subprocess.run(["xdg-open", os.path.dirname(path) if select else path])


class App(Root):
    def __init__(self):
        super().__init__()
        self.title(f"ดึงข้อมูลจาก PDF ด้วยการกวาดพื้นที่ → ตรวจสอบ → Excel  ({APP_VERSION})")
        self.geometry("1480x900")
        self.minsize(1100, 680)
        self.style = ttk.Style(self)
        self._setup_theme()
        size = self._load_settings().get("font_size", 10)
        self.font_size = size if isinstance(size, int) and FONT_MIN <= size <= FONT_MAX else 10
        # ฟอนต์ของข้อมูลที่อ่านได้ (ตาราง + ฟอร์ม) ปรับขนาดได้ด้วยปุ่ม A− / A+
        self.data_font = tkfont.Font(self, family=FONT, size=self.font_size)
        self.head_font = tkfont.Font(self, family=FONT, size=self.font_size, weight="bold")
        self.entry_font = tkfont.Font(self, family=FONT, size=self.font_size + 1)
        self._apply_font_size()
        self._hover = None

        self.q = queue.Queue()
        self.items = {}          # iid -> {"file","path","page","img","r","orig","idx"}
        self.files = []
        self.cur = None          # iid ของหน้าที่แสดงอยู่
        self.zoom = 1.0          # 1.0 = พอดีความกว้าง
        self.form_loaded = {}
        self.form_loaded_custom = {}
        self.busy = False
        self.cancel = False
        self.dirty = False       # มีข้อมูลที่ยังไม่ได้ export
        self.last_xlsx = None
        self._photo = None
        self._img_cache = (None, None, None)
        self._resize_job = None
        self._geom = None        # (x_off, y_off, กว้าง, สูง) ของภาพหน้าบน canvas ใช้แปลงพิกัดเมาส์
        # --- ช่องที่กำหนดเอง (ตัวกรองที่ผู้ใช้กวาดพื้นที่) ---
        self.custom = self._load_filters()   # [{"id","title","box":[x,y,w,h],"color"}]
        self.sel_custom = None
        self.title_w = 18       # ความกว้างช่องหัวข้อ (ตัวอักษร) ใช้เท่ากันทุกช่อง ลากปรับได้
        self._grip0 = (0, 20)
        self.filters_dirty = False
        self.draw_target = None  # id ของช่องที่กำลัง "กวาดพื้นที่ใหม่"
        self.cvars = {}          # id -> {"row","title","value","swatch","title_entry","value_entry"}
        self._drag0 = None
        self._drag_id = None
        self._title_job = None

        self._build()
        self._rebuild_custom_rows()
        self._setup_columns()
        self.protocol("WM_DELETE_WINDOW", self.on_close)
        self.after(100, self._poll)
        self.after(150, self.render_canvas)
        self.after(200, lambda: self.rpane.sashpos(0, int(self.rpane.winfo_height() * 0.42)))

    # ================= ธีม / สี / ฟอนต์ =================
    def _setup_theme(self):
        global FONT
        fams = set(tkfont.families(self))
        FONT = next((f for f in FONT_CHOICES if f in fams), FONT)
        self.option_add("*Font", (FONT, UI))
        self.configure(bg=C["bg"])
        st = self.style
        try:
            st.theme_use("clam")            # ธีมเดียวกันทั้ง Windows / mac ปรับสีได้ครบ
        except tk.TclError:
            pass
        st.configure(".", background=C["bg"], foreground=C["text"], font=(FONT, UI), bordercolor=C["border"],
                     lightcolor=C["card"], darkcolor=C["border"], troughcolor=C["track"], focuscolor=C["primary"])
        st.configure("TFrame", background=C["bg"])
        st.configure("Card.TFrame", background=C["card"])
        st.configure("TLabel", background=C["bg"])
        st.configure("Card.TLabel", background=C["card"])
        st.configure("Title.TLabel", background=C["card"], font=(FONT, UI+2, "bold"), foreground=C["text"])
        st.configure("Muted.TLabel", background=C["card"], foreground=C["muted"], font=(FONT, UI-1))
        st.configure("State.TLabel", background=C["card"], foreground=C["primary"], font=(FONT, UI, "bold"))
        st.configure("Info.TLabel", background=C["card"], foreground=C["text"], font=(FONT, UI))
        st.configure("Status.TLabel", background=C["card"], foreground=C["text"], font=(FONT, UI))
        # ปุ่ม: ปกติ (เทาอ่อน) / หลัก (น้ำเงิน) / สำเร็จ (เขียว) / อันตราย (แดงอ่อน)
        st.configure("TButton", padding=(12, 6), background=C["btn"], foreground=C["text"], relief="flat",
                     borderwidth=1, bordercolor=C["border"], font=(FONT, UI))
        st.map("TButton", background=[("disabled", C["btn"]), ("pressed", C["btn_hover"]), ("active", C["btn_hover"])],
               foreground=[("disabled", C["disabled"])])
        for name, bg, hover, fg in (("Primary", C["primary"], C["primary_dark"], "white"),
                                    ("Success", C["success"], C["success_dark"], "white"),
                                    ("Danger", C["danger_bg"], C["danger_hover"], C["danger"])):
            st.configure(f"{name}.TButton", background=bg, foreground=fg, bordercolor=bg,
                         font=(FONT, UI, "bold"), padding=(14, 7))
            st.map(f"{name}.TButton", background=[("disabled", C["btn"]), ("pressed", hover), ("active", hover)],
                   foreground=[("disabled", C["disabled"])], bordercolor=[("disabled", C["border"])])
        st.configure("Small.TButton", padding=(8, 3))
        # ปุ่มเปิด/ปิดโหมดกวาดพื้นที่ (ส้ม = กำลังกวาด)
        st.configure("Draw.Toolbutton", background=C["draw_bg"], foreground=C["draw"], padding=(14, 7),
                     font=(FONT, UI, "bold"), relief="flat", bordercolor=C["draw"])
        st.map("Draw.Toolbutton", background=[("selected", C["draw"]), ("active", C["draw_hover"])],
               foreground=[("selected", "white")])
        st.configure("Label.Toolbutton", background=C["btn"], foreground=C["muted"], padding=(12, 7),
                     font=(FONT, UI), relief="flat", bordercolor=C["border"])
        st.map("Label.Toolbutton", background=[("selected", C["head_bg"]), ("active", C["btn_hover"])],
               foreground=[("selected", C["primary"])])
        st.configure("TEntry", padding=(6, 4), fieldbackground="white", bordercolor=C["border"],
                     lightcolor=C["border"])
        st.map("TEntry", bordercolor=[("focus", C["primary"])], lightcolor=[("focus", C["primary"])],
               fieldbackground=[("disabled", C["bg"])])
        st.configure("TCombobox", padding=(6, 3), fieldbackground="white", arrowsize=14)
        st.map("TCombobox", fieldbackground=[("readonly", "white")], bordercolor=[("focus", C["primary"])])
        st.configure("Treeview", background="white", fieldbackground="white", foreground=C["text"],
                     bordercolor=C["border"], borderwidth=0)
        st.map("Treeview", background=[("selected", C["primary"])], foreground=[("selected", "white")])
        st.configure("Treeview.Heading", background=C["head_bg"], foreground=C["text"], relief="flat",
                     padding=(6, 6), bordercolor=C["border"])
        st.map("Treeview.Heading", background=[("active", C["btn_hover"])])
        st.configure("Horizontal.TProgressbar", background=C["primary"], troughcolor=C["track"],
                     bordercolor=C["track"], lightcolor=C["primary"], darkcolor=C["primary"], thickness=6)
        st.configure("TPanedwindow", background=C["bg"])
        st.configure("Sash", sashthickness=10, gripcount=0, background=C["bg"])
        st.configure("TScrollbar", background=C["btn"], troughcolor=C["card"], bordercolor=C["card"],
                     arrowcolor=C["muted"], relief="flat")
        st.configure("TSeparator", background=C["border"])

    def _card(self, parent, title=None, subtitle=None):
        """กล่องพื้นขาวมีเส้นขอบ (การ์ด) คืน (กรอบนอก, พื้นที่ด้านใน)"""
        outer = tk.Frame(parent, bg=C["card"], highlightthickness=1, highlightbackground=C["border"])
        body = ttk.Frame(outer, style="Card.TFrame", padding=(14, 10, 14, 12))
        body.pack(fill="both", expand=True)
        if title:
            head = ttk.Frame(body, style="Card.TFrame")
            head.pack(fill="x", pady=(0, 8))
            ttk.Label(head, text=title, style="Title.TLabel").pack(side="left")
            if subtitle:
                ttk.Label(head, text=subtitle, style="Muted.TLabel").pack(side="left", padx=(10, 0), pady=(3, 0))
            body.head = head
        return outer, body

    # ================= UI =================
    def _build(self):
        # ---- หัวแอป: ชื่อ + ขั้นตอนการใช้งาน ----
        top = tk.Frame(self, bg=C["header"])
        top.pack(fill="x")
        tk.Label(top, text="📄  PDF → Excel", bg=C["header"], fg="white",
                 font=(FONT, UI+6, "bold")).pack(side="left", padx=(18, 6), pady=10)
        tk.Label(top, text=f" {APP_VERSION} ", bg=C["primary"], fg="white",
                 font=(FONT, UI-1, "bold")).pack(side="left", pady=10)
        steps = tk.Frame(top, bg=C["header"])
        steps.pack(side="right", padx=18)
        for i, txt in enumerate(("เปิด PDF", "กวาดพื้นที่ + ตั้งหัวข้อ", "ตรวจค่า", "Export Excel"), start=1):
            tk.Label(steps, text=f" {i} ", bg=C["step"], fg=C["header"], font=(FONT, UI-1, "bold")).pack(side="left")
            tk.Label(steps, text=f" {txt}", bg=C["header"], fg="#dbe4f3", font=(FONT, UI)).pack(side="left")
            if i < 4:
                tk.Label(steps, text="  ›  ", bg=C["header"], fg="#7f93b5", font=(FONT, UI+2)).pack(side="left")

        # ---- แถบเครื่องมือ ----
        bar_o = tk.Frame(self, bg=C["card"], highlightthickness=1, highlightbackground=C["border"])
        bar_o.pack(fill="x")
        bar = ttk.Frame(bar_o, style="Card.TFrame", padding=(14, 8))
        bar.pack(fill="x")
        self.btn_open = ttk.Button(bar, text="📂  เปิด PDF…", style="Primary.TButton", command=self.choose)
        self.btn_open.pack(side="left")
        self.btn_stop = ttk.Button(bar, text="■  หยุด", command=self.stop, state="disabled")
        self.btn_stop.pack(side="left", padx=(8, 0))
        ttk.Separator(bar, orient="vertical").pack(side="left", fill="y", padx=14, pady=2)
        self.btn_export = ttk.Button(bar, text="💾  Export Excel", style="Success.TButton",
                                     command=self.export, state="disabled")
        self.btn_export.pack(side="left")
        self.btn_xlsx = ttk.Button(bar, text="📄  เปิดไฟล์ Excel", command=self.open_xlsx, state="disabled")
        self.btn_xlsx.pack(side="left", padx=(8, 0))
        self.btn_folder = ttk.Button(bar, text="📁  เปิดโฟลเดอร์", command=self.open_folder, state="disabled")
        self.btn_folder.pack(side="left", padx=(8, 0))
        fbox = ttk.Frame(bar, style="Card.TFrame")
        fbox.pack(side="right")
        ttk.Label(fbox, text="ขนาดตัวอักษร", style="Muted.TLabel").pack(side="left", padx=(0, 6))
        ttk.Button(fbox, text="A−", width=3, style="Small.TButton", command=lambda: self.change_font(-1)).pack(side="left")
        self.font_lbl = tk.StringVar(value=str(self.font_size))
        ttk.Label(fbox, textvariable=self.font_lbl, width=3, anchor="center", style="Card.TLabel").pack(side="left")
        ttk.Button(fbox, text="A+", width=3, style="Small.TButton", command=lambda: self.change_font(1)).pack(side="left")

        # ---- แถบสถานะด้านล่าง ----
        sb_o = tk.Frame(self, bg=C["card"], highlightthickness=1, highlightbackground=C["border"])
        sb_o.pack(side="bottom", fill="x")
        sb = ttk.Frame(sb_o, style="Card.TFrame", padding=(14, 6))
        sb.pack(fill="x")
        self.status = tk.StringVar(value="พร้อมใช้งาน — เริ่มจากกด \"เปิด PDF\" หรือลากไฟล์มาวาง")
        ttk.Label(sb, textvariable=self.status, style="Status.TLabel").pack(side="left")
        self.progress = ttk.Progressbar(sb, mode="determinate", length=260)
        self.progress.pack(side="right")

        paned = ttk.Panedwindow(self, orient="horizontal")
        paned.pack(fill="both", expand=True, padx=12, pady=12)
        left = ttk.Frame(paned)
        right = ttk.Frame(paned)
        paned.add(left, weight=3)
        paned.add(right, weight=2)
        self._build_left(left)
        self._build_right(right)

        for key, fn in (("<Control-o>", self.choose), ("<Control-s>", self.export),
                        ("<Control-equal>", lambda: self.change_font(1)), ("<Control-plus>", lambda: self.change_font(1)),
                        ("<Control-minus>", lambda: self.change_font(-1)),
                        ("<Prior>", lambda: self.step(-1)), ("<Next>", lambda: self.step(1)),
                        ("<Escape>", self._exit_draw)):
            self.bind(key, lambda e, fn=fn: (fn(), "break")[1])
        if HAS_DND:
            for w in (self, self.canvas, self.tree):
                w.drop_target_register(DND_FILES)
                w.dnd_bind("<<Drop>>", self._on_drop)

    def _build_left(self, left):
        outer, card = self._card(left, "ภาพเอกสาร", "ลากเมาส์ครอบข้อความเพื่อสร้างช่องข้อมูล")
        outer.pack(fill="both", expand=True, padx=(0, 6))
        self.page_lbl = tk.StringVar(value="")
        ttk.Label(card.head, textvariable=self.page_lbl, style="State.TLabel").pack(side="right")

        nav = ttk.Frame(card, style="Card.TFrame")
        nav.pack(fill="x", pady=(0, 8))
        self.draw_mode = tk.BooleanVar(value=False)
        ttk.Checkbutton(nav, text="✚  กวาดพื้นที่เพิ่มช่องข้อมูล", style="Draw.Toolbutton", variable=self.draw_mode,
                        command=self._on_draw_toggle).pack(side="left")
        self.show_labels = tk.BooleanVar(value=self._load_settings().get("show_labels", True) is not False)
        ttk.Checkbutton(nav, text="🏷  หัวข้อในกรอบ", style="Label.Toolbutton", variable=self.show_labels,
                        command=self._on_labels_toggle).pack(side="left", padx=(8, 0))
        ttk.Button(nav, text="◀  หน้าก่อน", command=lambda: self.step(-1)).pack(side="left", padx=(12, 0))
        ttk.Button(nav, text="หน้าถัดไป  ▶", command=lambda: self.step(1)).pack(side="left", padx=(6, 0))
        ttk.Button(nav, text="พอดีหน้าจอ", command=lambda: self.set_zoom(1.0)).pack(side="right")
        ttk.Button(nav, text="+", width=3, style="Small.TButton",
                   command=lambda: self.set_zoom(self.zoom * 1.25)).pack(side="right", padx=(2, 8))
        self.zoom_lbl = tk.StringVar(value="100%")
        ttk.Label(nav, textvariable=self.zoom_lbl, width=5, anchor="center", style="Card.TLabel").pack(side="right")
        ttk.Button(nav, text="−", width=3, style="Small.TButton",
                   command=lambda: self.set_zoom(self.zoom / 1.25)).pack(side="right", padx=2)

        self.draw_hint = tk.StringVar(value="")
        self.hint_lbl = tk.Label(card, textvariable=self.draw_hint, bg=C["draw_bg"], fg=C["draw"],
                                 font=(FONT, UI, "bold"), anchor="w", padx=10, pady=5)
        self.draw_hint.trace_add("write", lambda *a: self._show_hint())

        self.canvas_box = box = tk.Frame(card, bg=C["canvas"])
        box.pack(fill="both", expand=True)
        self.canvas = tk.Canvas(box, bg=C["canvas"], highlightthickness=0)
        vs = ttk.Scrollbar(box, orient="vertical", command=self.canvas.yview)
        hs = ttk.Scrollbar(box, orient="horizontal", command=self.canvas.xview)
        self.canvas.configure(yscrollcommand=vs.set, xscrollcommand=hs.set)
        self.canvas.grid(row=0, column=0, sticky="nsew")
        vs.grid(row=0, column=1, sticky="ns")
        hs.grid(row=1, column=0, sticky="ew")
        box.rowconfigure(0, weight=1)
        box.columnconfigure(0, weight=1)
        self.canvas.bind("<Configure>", self._on_canvas_resize)
        self.canvas.bind("<MouseWheel>", self._on_wheel)
        self.canvas.bind("<Button-4>", lambda e: self.canvas.yview_scroll(-3, "units"))
        self.canvas.bind("<Button-5>", lambda e: self.canvas.yview_scroll(3, "units"))
        self.canvas.bind("<ButtonPress-1>", self._on_press)
        self.canvas.bind("<B1-Motion>", self._on_drag)
        self.canvas.bind("<ButtonRelease-1>", self._on_release)
        ttk.Label(card, text="กรอบเส้นประ = พื้นที่ที่กวาดไว้ (ใช้กับทุกหน้า ระบบจัดตำแหน่งให้ตรงแต่ละหน้าอัตโนมัติ)  •  "
                             "Ctrl + ล้อเมาส์ = ซูม", style="Muted.TLabel").pack(fill="x", pady=(8, 0))

    def _on_labels_toggle(self):
        """กดซ่อน/แสดงป้ายหัวข้อข้างกรอบบนภาพ PDF (จำค่าไว้ใช้ครั้งต่อไป)"""
        self._save_settings()
        self.render_canvas()
        self.status.set("แสดงหัวข้อในกรอบ" if self.show_labels.get() else "ซ่อนหัวข้อในกรอบ (กดปุ่ม 🏷 อีกครั้งเพื่อแสดง)")

    def _show_hint(self):
        if self.draw_hint.get():
            self.hint_lbl.pack(fill="x", pady=(0, 8), before=self.canvas_box)
        else:
            self.hint_lbl.pack_forget()

    def _build_right(self, right):
        # แบ่งขวาเป็น 2 การ์ดลากปรับสูง-ต่ำได้ : ตารางข้อมูล (บน) / ช่องข้อมูล (ล่าง)
        self.rpane = ttk.Panedwindow(right, orient="vertical")
        self.rpane.pack(fill="both", expand=True, padx=(6, 0))
        top = ttk.Frame(self.rpane)
        self.rpane.add(top, weight=3)
        outer, card = self._card(top, "ข้อมูลที่อ่านได้", "คลิกแถวเพื่อดูภาพและแก้ไข")
        outer.pack(fill="both", expand=True, pady=(0, 6))
        legend = ttk.Frame(card.head, style="Card.TFrame")
        legend.pack(side="right")
        for txt, color in (("ครบ", "white"), ("ต้องตรวจ", ROW_BG["warn"][0]), ("แก้ไขแล้ว", ROW_BG["edited"][0])):
            tk.Label(legend, text=f" {txt} ", bg=color, fg=C["text"], font=(FONT, UI-1),
                     highlightthickness=1, highlightbackground=C["border"]).pack(side="left", padx=2)
        tbox = tk.Frame(card, bg=C["border"], highlightthickness=1, highlightbackground=C["border"])
        tbox.pack(fill="both", expand=True)
        self.tree = ttk.Treeview(tbox, show="headings", selectmode="browse")
        for kind, (even, odd) in ROW_BG.items():
            self.tree.tag_configure(f"{kind}0", background=even)
            self.tree.tag_configure(f"{kind}1", background=odd)
        self.tree.tag_configure("grey", foreground=C["muted"])
        self.tree.tag_configure("hover", background=HOVER_BG)
        self.tree.bind("<Motion>", self._on_tree_motion)
        self.tree.bind("<Leave>", lambda e: self._set_hover(None))
        vs = ttk.Scrollbar(tbox, orient="vertical", command=self.tree.yview)
        hs = ttk.Scrollbar(tbox, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=vs.set, xscrollcommand=hs.set)
        self.tree.grid(row=0, column=0, sticky="nsew")
        vs.grid(row=0, column=1, sticky="ns")
        hs.grid(row=1, column=0, sticky="ew")
        tbox.rowconfigure(0, weight=1)
        tbox.columnconfigure(0, weight=1)
        self.tree.bind("<<TreeviewSelect>>", self._on_select)

        bottom = ttk.Frame(self.rpane)
        self.rpane.add(bottom, weight=2)
        outer, self.tab_custom = self._card(bottom, "ช่องข้อมูล", "ตั้งหัวข้อ • เลือกชนิดข้อมูล • แก้ค่าของหน้านี้")
        outer.pack(fill="both", expand=True, pady=(6, 0))
        self._build_custom_tab(self.tab_custom)
        self._set_form_state(False)

    def _build_custom_tab(self, tab):
        holder = tk.Frame(tab, bg=C["card"])
        holder.pack(fill="both", expand=True)
        self.ccanvas = tk.Canvas(holder, height=90, highlightthickness=0, bg=C["card"])
        cs = ttk.Scrollbar(holder, orient="vertical", command=self.ccanvas.yview)
        self.ccanvas.configure(yscrollcommand=cs.set)
        self.crow_frame = ttk.Frame(self.ccanvas, style="Card.TFrame")
        win = self.ccanvas.create_window((0, 0), window=self.crow_frame, anchor="nw")
        self.crow_frame.bind("<Configure>", lambda e: self.ccanvas.configure(scrollregion=self.ccanvas.bbox("all")))
        self.ccanvas.bind("<Configure>", lambda e: self.ccanvas.itemconfigure(win, width=e.width))
        self.ccanvas.pack(side="left", fill="both", expand=True)
        cs.pack(side="right", fill="y")

        self.info = tk.StringVar(value="")
        ttk.Label(tab, textvariable=self.info, style="Info.TLabel").pack(anchor="w", pady=(8, 0))
        pbtns = ttk.Frame(tab, style="Card.TFrame")
        pbtns.pack(fill="x", pady=(8, 0))
        ttk.Label(pbtns, text="ค่าในหน้านี้", style="Muted.TLabel", width=11).pack(side="left")
        self.btn_save = ttk.Button(pbtns, text="✔  บันทึกค่า (Enter)", style="Primary.TButton", command=self.save)
        self.btn_save.pack(side="left")
        self.btn_save_next = ttk.Button(pbtns, text="บันทึกแล้วไปหน้าถัดไป  ▶", command=self.save_next)
        self.btn_save_next.pack(side="left", padx=8)
        self.btn_revert = ttk.Button(pbtns, text="↺  คืนค่าที่ OCR อ่านได้", command=self.revert)
        self.btn_revert.pack(side="right")
        ttk.Separator(tab).pack(fill="x", pady=10)
        btns = ttk.Frame(tab, style="Card.TFrame")
        btns.pack(fill="x")
        ttk.Label(btns, text="ตัวกรอง", style="Muted.TLabel", width=11).pack(side="left")
        self.btn_fsave = ttk.Button(btns, text="💾  บันทึกตัวกรอง", style="Primary.TButton", command=self.save_filters)
        self.btn_fsave.pack(side="left")
        ttk.Button(btns, text="↻  กวาดพื้นที่ใหม่", command=self.redraw_selected).pack(side="left", padx=8)
        ttk.Button(btns, text="🗑  ล้างทั้งหมด", style="Danger.TButton", command=self.clear_all).pack(side="right")
        ttk.Button(btns, text="🗑  ลบที่เลือก", style="Danger.TButton", command=self.delete_selected).pack(side="right", padx=8)
        foot = ttk.Frame(tab, style="Card.TFrame")
        foot.pack(fill="x", pady=(10, 0))
        self.filter_state = tk.StringVar(value="")
        ttk.Label(foot, textvariable=self.filter_state, style="State.TLabel").pack(side="left")
        ttk.Label(foot, text=f"เก็บในเครื่อง: …{os.sep}{FILTERS.parent.name}{os.sep}{FILTERS.name}", style="Muted.TLabel").pack(side="right")

    # ================= ช่องที่กำหนดเอง : โหลด/บันทึกตัวกรอง =================
    def _load_filters(self):
        try:
            data = json.loads(FILTERS.read_text(encoding="utf8"))
            out, seen = [], set()
            for f in data.get("fields", []):
                box = [float(v) for v in f["box"]]
                fid = str(f["id"])
                if len(box) != 4 or fid in seen or not all(0.0 <= v <= 1.0 for v in box) or box[2] <= 0 or box[3] <= 0:
                    continue
                seen.add(fid)
                out.append({"id": fid, "title": str(f.get("title") or "").strip() or f"ช่องที่ {len(out) + 1}",
                            "box": box, "color": str(f.get("color") or CUSTOM_COLORS[len(out) % len(CUSTOM_COLORS)]),
                            "kind": f.get("kind") if f.get("kind") in KIND_LABEL else "auto"})
            return out
        except Exception:  # noqa  ไม่มีไฟล์/ไฟล์เสีย -> เริ่มจากไม่มีตัวกรอง
            return []

    def _validate_titles(self):
        for f in self.custom:
            if not f["title"].strip():
                cv = self.cvars.get(f["id"])
                messagebox.showwarning("ยังไม่ได้ตั้งหัวข้อ", "กรุณากรอกหัวข้อให้ครบทุกช่องก่อน")
                if cv:
                    cv["title_entry"].focus_set()
                return False
        return True

    def save_filters(self):
        """บันทึกตัวกรองทั้งชุด (หัวข้อ + พื้นที่ที่กวาด) ลงไฟล์ในเครื่อง ใช้กับ PDF ครั้งต่อไป"""
        if not self._validate_titles():
            return False
        data = {"version": 1, "fields": [{"id": f["id"], "title": f["title"].strip(), "box": f["box"],
                                          "color": f["color"], "kind": f.get("kind", "auto")} for f in self.custom]}
        try:
            FILTERS.parent.mkdir(parents=True, exist_ok=True)
            tmp = FILTERS.with_suffix(".tmp")
            tmp.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf8")
            os.replace(tmp, FILTERS)
        except Exception as e:  # noqa
            messagebox.showerror("บันทึกตัวกรองไม่ได้", f"{FILTERS}\n\n{e}")
            return False
        self.filters_dirty = False
        self._update_filter_state()
        self.status.set(f"บันทึกตัวกรอง {len(self.custom)} ช่องแล้ว — จะใช้กับ PDF ครั้งต่อไปอัตโนมัติ")
        return True

    def _update_filter_state(self):
        n = len(self.custom)
        if self.filters_dirty:
            self.filter_state.set(f"● ยังไม่ได้บันทึกตัวกรอง ({n} ช่อง) — กด \"บันทึกตัวกรอง\"")
        else:
            self.filter_state.set(f"✓ บันทึกตัวกรองแล้ว ({n} ช่อง)" if n else "ยังไม่มีช่องที่กำหนดเอง")

    # ================= ช่องที่กำหนดเอง : รายการ / กวาดพื้นที่ / ลบ =================
    def _field(self, fid):
        return next((f for f in self.custom if f["id"] == fid), None)

    def _rebuild_custom_rows(self):
        for w in self.crow_frame.winfo_children():
            w.destroy()
        self.cvars = {}
        if not self.custom:
            tk.Label(self.crow_frame, bg=C["card"], fg=C["muted"], font=(FONT, UI + 1), justify="left",
                     text="ยังไม่มีช่องข้อมูล\n\n1) เปิด PDF   2) กดปุ่มสีส้ม \"✚ กวาดพื้นที่เพิ่มช่องข้อมูล\"\n"
                          "3) ลากเมาส์ครอบข้อความบนภาพ   4) ตั้งหัวข้อ แล้วกด \"บันทึกตัวกรอง\""
                     ).pack(anchor="w", padx=8, pady=12)
        else:
            hdr = ttk.Frame(self.crow_frame, style="Card.TFrame")
            hdr.pack(fill="x", pady=(0, 4))
            ttk.Label(hdr, text="", width=3, style="Card.TLabel").pack(side="left", padx=(6, 4))
            ttk.Label(hdr, text="หัวข้อ (ชื่อคอลัมน์)", style="Muted.TLabel").pack(side="left")
            grip = tk.Label(hdr, text=" ⇔ ลากปรับความกว้าง ", cursor="sb_h_double_arrow", fg=C["primary"],
                            bg=C["head_bg"], font=(FONT, UI - 1))
            grip.pack(side="left", padx=8)
            grip.bind("<ButtonPress-1>", self._grip_start)
            grip.bind("<B1-Motion>", self._grip_drag)
            ttk.Label(hdr, text="ชนิดข้อมูล (กรองเฉพาะ)", style="Muted.TLabel").pack(side="left", padx=(6, 0))
            ttk.Label(hdr, text="ค่าที่อ่านได้ (หน้านี้)", style="Muted.TLabel").pack(side="left", padx=(30, 0))
        neutral = C["border"]
        for f in self.custom:
            fid = f["id"]
            row = tk.Frame(self.crow_frame, highlightthickness=2, bg=C["card"], padx=4, pady=4,
                           highlightbackground=SELECT_ROW_BG if fid == self.sel_custom else neutral)
            row.pack(fill="x", pady=3)
            sw = tk.Label(row, bg=f["color"], width=2, cursor="hand2")
            sw.pack(side="left", padx=(2, 8), fill="y")
            tv, vv = tk.StringVar(value=f["title"]), tk.StringVar()
            te = ttk.Entry(row, textvariable=tv, font=(FONT, UI + 1), width=self.title_w)
            te.pack(side="left")
            kv = tk.StringVar(value=KIND_LABEL.get(f.get("kind", "auto"), KIND_LABEL["auto"]))
            kc = ttk.Combobox(row, textvariable=kv, values=[v for _, v in core.KINDS], state="readonly",
                              width=16, font=(FONT, UI))
            kc.pack(side="left", padx=(6, 0))
            kc.bind("<<ComboboxSelected>>", lambda e, fid=fid, kv=kv: self._on_kind_change(fid, KIND_BY_LABEL[kv.get()]))
            ve = ttk.Entry(row, textvariable=vv, font=self.entry_font)
            ve.pack(side="left", fill="x", expand=True, padx=(6, 2))
            mk = tk.Label(row, text="", width=3, font=(FONT, UI + 2, "bold"), bg=C["card"])
            mk.pack(side="left", padx=(0, 4))
            tv.trace_add("write", lambda *a, fid=fid, tv=tv: self._on_title_change(fid, tv.get()))
            sw.bind("<Button-1>", lambda e, fid=fid: self._select_custom(fid))
            for w in (te, ve):
                w.bind("<FocusIn>", lambda e, fid=fid: self._select_custom(fid))
            te.bind("<Return>", lambda e: self.save_filters())
            ve.bind("<Return>", lambda e: self.save())
            self.cvars[fid] = {"row": row, "title": tv, "value": vv, "swatch": sw,
                               "title_entry": te, "value_entry": ve, "mark": mk}
        self._update_filter_state()

    def _grip_start(self, e):
        self._grip0 = (e.x_root, self.title_w)

    def _grip_drag(self, e):
        """ลากแถบหัวตาราง: ปรับความกว้างช่องหัวข้อของ "ทุกช่อง" พร้อมกัน (ช่องค่าที่อ่านได้ยืดตามอัตโนมัติ)"""
        x0, w0 = self._grip0
        cw = max(tkfont.Font(font=(FONT, UI + 1)).measure("0"), 1)
        self.title_w = max(8, min(60, w0 + int((e.x_root - x0) / cw)))
        for cv in self.cvars.values():
            cv["title_entry"].config(width=self.title_w)

    def _setup_columns(self):
        """คอลัมน์ตาราง = ไฟล์, หน้า, ช่องมาตรฐาน, ช่องที่กำหนดเอง, สถานะ"""
        cols = ["file", "page"] + [f["id"] for f in self.custom] + ["state"]
        self.tree["displaycolumns"] = "#all"     # ต้องรีเซ็ตก่อน ไม่งั้น Tk ฟ้องคอลัมน์เก่าที่เพิ่งถูกลบ
        self.tree["columns"] = cols
        fixed = {"file": ("ชื่อไฟล์", 120, "w"), "page": ("หน้า", 44, "center"), "state": ("สถานะ", 110, "w")}
        titles = {f["id"]: f["title"] for f in self.custom}
        for c in cols:
            text, width, anchor = fixed.get(c, (titles.get(c, ""), 110, "w"))
            self.tree.heading(c, text=text)
            self.tree.column(c, width=width, minwidth=40, anchor=anchor, stretch=c == "file")
        for iid in self.tree.get_children():
            self._refresh_row(iid)

    def _custom_changed(self):
        """เรียกหลังเพิ่ม/ลบ/กวาดใหม่: อัปเดตรายการ ตาราง ภาพ และสถานะ 'ยังไม่ได้บันทึก'"""
        self.filters_dirty = True
        self._rebuild_custom_rows()
        self._setup_columns()
        self._load_form(self.items.get(self.cur))
        self.render_canvas()
        if self.items:
            self.dirty = True

    def _on_title_change(self, fid, text):
        f = self._field(fid)
        if f is None or f["title"] == text:
            return
        f["title"] = text
        self.filters_dirty = True
        self._update_filter_state()
        if fid in self.tree["columns"]:
            self.tree.heading(fid, text=text)
        if self._title_job:
            self.after_cancel(self._title_job)
        self._title_job = self.after(250, self.render_canvas)

    def _on_kind_change(self, fid, kind):
        """เปลี่ยนชนิดข้อมูลของช่อง -> อ่านช่องนั้นใหม่ทุกหน้าด้วยตัวกรองใหม่"""
        f = self._field(fid)
        if f is None or f.get("kind", "auto") == kind:
            return
        f["kind"] = kind
        self.filters_dirty = True
        self._update_filter_state()
        for it in self.items.values():
            if it["r"]:
                for key in ("custom", "_custom_orig", "_used"):
                    it["r"].get(key, {}).pop(fid, None)
                it["r"].get("_adjusted", set()).discard(fid)
                it["r"]["_edited"] = self._is_edited(it)
        for iid in self.tree.get_children():
            self._refresh_row(iid)
        self._load_form(self.items.get(self.cur))
        self.status.set(f"ชนิดข้อมูล \"{f['title']}\" = {KIND_LABEL[kind]} — กำลังอ่านใหม่…" if self.items else
                        f"ชนิดข้อมูล \"{f['title']}\" = {KIND_LABEL[kind]}")
        self._maybe_sweep()

    def _kinds(self):
        return {f["id"]: f.get("kind", "auto") for f in list(self.custom)}

    def _select_custom(self, fid, scroll=True):
        if fid == self.sel_custom and not scroll:
            return
        self.sel_custom = fid
        neutral = C["border"]
        for i, cv in self.cvars.items():
            cv["row"].config(highlightbackground=SELECT_ROW_BG if i == fid else neutral)
        self.render_canvas(scroll_to=fid if scroll else None)

    def _on_draw_toggle(self):
        if self.draw_mode.get() and self._geom is None:
            self.draw_mode.set(False)
            messagebox.showinfo("ยังไม่มีภาพ PDF", "กรุณาเปิดไฟล์ PDF ก่อน แล้วจึงกวาดพื้นที่")
            return
        on = self.draw_mode.get()
        self.canvas.config(cursor="crosshair" if on else "")
        if on:
            f = self._field(self.draw_target) if self.draw_target else None
            self.draw_hint.set(f"ลากเมาส์ครอบข้อความ เพื่อกวาดพื้นที่ใหม่ให้ \"{f['title']}\" (Esc = ยกเลิก)" if f
                               else "โหมดกวาดพื้นที่: ลากเมาส์ครอบข้อความบนภาพ (Esc = ออก)")
        else:
            self.draw_hint.set("")
            self.draw_target = None

    def _exit_draw(self):
        if self.draw_mode.get():
            self.draw_mode.set(False)
            self._on_draw_toggle()

    def _on_press(self, e):
        if self.draw_mode.get():
            self._drag0 = (self.canvas.canvasx(e.x), self.canvas.canvasy(e.y))
            self._drag_id = None
        else:
            self.canvas.scan_mark(e.x, e.y)     # ไม่ใช่โหมดกวาด: ลากเพื่อเลื่อนภาพ

    def _on_drag(self, e):
        if not self.draw_mode.get():
            self.canvas.scan_dragto(e.x, e.y, gain=1)
            return
        if self._drag0 is None:
            return
        x0, y0 = self._drag0
        x1, y1 = self.canvas.canvasx(e.x), self.canvas.canvasy(e.y)
        if self._drag_id is None:
            self._drag_id = self.canvas.create_rectangle(x0, y0, x1, y1, outline="#ff1744", width=2, dash=(5, 3))
        else:
            self.canvas.coords(self._drag_id, x0, y0, x1, y1)

    def _on_release(self, e):
        if not self.draw_mode.get() or self._drag0 is None:
            return
        x0, y0 = self._drag0
        x1, y1 = self.canvas.canvasx(e.x), self.canvas.canvasy(e.y)
        self._drag0 = None
        if self._drag_id is not None:
            self.canvas.delete(self._drag_id)
            self._drag_id = None
        if self._geom is None or abs(x1 - x0) < MIN_DRAG or abs(y1 - y0) < MIN_DRAG:
            return                                  # ลากสั้นเกินไป = คลิกเฉยๆ
        gx, gy, dw, dh = self._geom

        def clamp(v):
            return min(max(v, 0.0), 1.0)
        nx0, nx1 = clamp((min(x0, x1) - gx) / dw), clamp((max(x0, x1) - gx) / dw)
        ny0, ny1 = clamp((min(y0, y1) - gy) / dh), clamp((max(y0, y1) - gy) / dh)
        if nx1 - nx0 < 0.004 or ny1 - ny0 < 0.004:
            return
        self._add_field([nx0, ny0, nx1 - nx0, ny1 - ny0])

    def _add_field(self, box):
        """เพิ่มช่องใหม่จากพื้นที่ที่กวาด (หรือแทนที่พื้นที่ของช่องที่เลือกไว้เมื่อ 'กวาดพื้นที่ใหม่')"""
        if self.draw_target and self._field(self.draw_target):
            f = self._field(self.draw_target)
            f["box"] = box
            for it in self.items.values():          # ค่าเดิมของพื้นที่เก่าไม่ถูกต้องแล้ว -> อ่านใหม่
                if it["r"]:
                    it["r"].get("custom", {}).pop(f["id"], None)
                    it["r"].get("_custom_orig", {}).pop(f["id"], None)
                    it["r"].get("_used", {}).pop(f["id"], None)
            self._exit_draw()
        else:
            used = {f["color"] for f in self.custom}
            color = next((c for c in CUSTOM_COLORS if c not in used), CUSTOM_COLORS[len(self.custom) % len(CUSTOM_COLORS)])
            n = len(self.custom) + 1
            titles = {f["title"] for f in self.custom}
            while f"ช่องที่ {n}" in titles:
                n += 1
            f = {"id": "c_" + uuid.uuid4().hex[:8], "title": f"ช่องที่ {n}", "box": box, "color": color, "kind": "auto"}
            self.custom.append(f)
        self.sel_custom = f["id"]
        self._custom_changed()
        te = self.cvars[f["id"]]["title_entry"]
        te.focus_set()
        te.select_range(0, "end")
        self.status.set("เพิ่มช่องแล้ว — พิมพ์หัวข้อ แล้วกด \"บันทึกตัวกรอง\"" + (
            " (ค่าจะอ่านเมื่อ OCR หลักเสร็จ)" if self.busy else ""))
        self._maybe_sweep()

    def redraw_selected(self):
        f = self._field(self.sel_custom)
        if f is None:
            messagebox.showinfo("เลือกช่องก่อน", "คลิกเลือกช่องในรายการก่อน แล้วกด \"กวาดพื้นที่ใหม่\"")
            return
        if self._geom is None:
            messagebox.showinfo("ยังไม่มีภาพ PDF", "กรุณาเปิดไฟล์ PDF ก่อน")
            return
        self.draw_target = f["id"]
        self.draw_mode.set(True)
        self._on_draw_toggle()

    def delete_selected(self):
        """ลบช่องที่เลือก: ลบกรอบพื้นที่บนภาพ PDF + คอลัมน์ในตาราง/Excel + ค่าที่อ่านได้ของช่องนั้น"""
        f = self._field(self.sel_custom)
        if f is None:
            messagebox.showinfo("เลือกช่องก่อน", "คลิกเลือกช่องในรายการ (หรือคลิกกรอบเส้นประบนภาพ) ก่อน แล้วกด \"ลบที่เลือก\"")
            return
        self._remove_field(f)
        self.status.set(f"ลบช่อง \"{f['title']}\" และเคลียร์พื้นที่บนภาพแล้ว (กด \"บันทึกตัวกรอง\" เพื่อยืนยันถาวร)")

    def clear_all(self):
        if not self.custom:
            return
        if not messagebox.askyesno("ล้างทั้งหมด", f"ลบช่องที่กำหนดเองทั้ง {len(self.custom)} ช่อง "
                                                    "และเคลียร์พื้นที่ทั้งหมดบนภาพ PDF หรือไม่?"):
            return
        for f in list(self.custom):
            self._remove_field(f, refresh=False)
        self._custom_changed()
        self.status.set("ล้างช่องที่กำหนดเองทั้งหมดแล้ว (กด \"บันทึกตัวกรอง\" เพื่อยืนยันถาวร)")

    def _remove_field(self, f, refresh=True):
        self.custom.remove(f)
        for it in self.items.values():
            if it["r"]:
                it["r"].get("custom", {}).pop(f["id"], None)
                it["r"].get("_custom_orig", {}).pop(f["id"], None)
                it["r"]["_edited"] = self._is_edited(it)
        if self.sel_custom == f["id"]:
            self.sel_custom = None
        if self.draw_target == f["id"]:
            self._exit_draw()
        if refresh:
            self._custom_changed()

    # ================= เปิดไฟล์ / OCR =================
    def choose(self):
        if self.busy or not self._confirm_discard():
            return
        files = filedialog.askopenfilenames(title="เลือกไฟล์ PDF", filetypes=[("PDF", "*.pdf")])
        if files:
            self.start(list(files))

    def _on_drop(self, event):
        files = [f for f in self.tk.splitlist(event.data) if f.lower().endswith(".pdf")]
        if not files:
            messagebox.showwarning("ไฟล์ไม่ถูกต้อง", "กรุณาวางไฟล์ .pdf เท่านั้น")
        elif self.busy:
            messagebox.showinfo("กำลังทำงาน", "รอให้ OCR ชุดปัจจุบันเสร็จ หรือกด \"หยุด\" ก่อน")
        elif self._confirm_discard():
            self.start(files)

    def _confirm_discard(self, action="เปิดไฟล์ใหม่"):
        if not (self.dirty and self.items):
            return True
        return messagebox.askyesno("ยังไม่ได้ Export",
                                   f"ข้อมูลชุดปัจจุบันยังไม่ได้ Export เป็น Excel\nต้องการ{action}และทิ้งข้อมูลเดิมหรือไม่?")

    def _set_running(self, running):
        self.busy = running
        self.btn_open.config(state="disabled" if running else "normal")
        self.btn_stop.config(state="normal" if running else "disabled")
        if running:
            for b in (self.btn_export, self.btn_xlsx, self.btn_folder):
                b.config(state="disabled")
        else:
            if any(it["r"] is not None for it in self.items.values()):
                self.btn_export.config(state="normal")
            if self.last_xlsx:
                self.btn_xlsx.config(state="normal")
                self.btn_folder.config(state="normal")

    def start(self, files):
        self._exit_draw()
        self.files = files
        self.items.clear()
        self.tree.delete(*self.tree.get_children())
        self.cur, self.form_loaded, self.form_loaded_custom = None, {}, {}
        self._img_cache = (None, None, None)
        self.dirty, self.last_xlsx, self._hover = False, None, None
        self.btn_xlsx.config(text="📄 เปิดไฟล์ Excel")
        self._load_form(None)
        self.render_canvas()
        self.cancel = False
        self._set_running(True)
        self.progress.config(value=0, maximum=1)
        threading.Thread(target=self._work, args=(files,), daemon=True).start()

    def stop(self):
        self.cancel = True
        self.status.set("กำลังหยุด… (รอหน้าปัจจุบันเสร็จ)")

    def _ref_shapes(self):
        """รูปแบบค่าของหน้าแรก (ต้นแบบ) {id ช่อง: shape} จากค่าปัจจุบัน รวมที่ผู้ใช้แก้แล้ว"""
        kids = self.tree.get_children()
        it = self.items.get(kids[0]) if kids else None
        if not it or it["r"] is None:
            return {}
        cv = it["r"].get("custom") or {}
        return {f["id"]: core.shape(cv[f["id"]]) for f in self.custom if str(cv.get(f["id"], "")).strip()}

    def _snapshot_custom(self):
        return {f["id"]: tuple(f["box"]) for f in list(self.custom)}

    def _work(self, files):
        """เธรดแยก: (1) เรนเดอร์ภาพตัวอย่างทุกหน้าให้ดูได้ทันที (2) OCR ทีละหน้า + อ่านช่องที่กำหนดเอง"""
        q = self.q
        pages = []
        q.put(("status", "กำลังเปิด PDF…"))
        for fi, f in enumerate(files):
            try:
                for page, _n, img in core.render_pages(f, dpi=PREVIEW_DPI):
                    iid = f"{fi}:{page}"
                    pages.append(iid)
                    q.put(("preview", iid, f, page, img.convert("L")))
            except Exception as e:  # noqa
                q.put(("error", f"เปิดไฟล์ไม่ได้ {Path(f).name}: {e}"))
        if not pages:
            q.put(("end", False, 0))
            return
        try:
            if self.custom:
                q.put(("status", "กำลังโหลดโมเดล OCR…"))
                core.get_engine()
        except Exception as e:  # noqa
            q.put(("error", f"โหลดโมเดล OCR ไม่ได้: {e}"))
            q.put(("end", False, 0))
            return
        done = 0
        ref, ref_img = {}, None
        for fi, f in enumerate(files):
            if self.cancel:
                break
            name = Path(f).name
            try:
                for page, n, img in core.render_pages(f):
                    if self.cancel:
                        break
                    q.put(("status", f"กำลังอ่านพื้นที่ที่กวาดไว้ {name} หน้า {page}/{n}"))
                    r = {"file": name}
                    snap = self._snapshot_custom()          # ช่องที่กำหนดเอง ณ ตอนนี้
                    first = ref_img is None
                    shift = (0.0, 0.0) if first else core.estimate_shift(ref_img, img)
                    if snap:
                        r["custom"], r["_adjusted"], r["_used"] = core.read_regions_checked(
                            img, list(snap.items()), ref, shift, None if first else ref_img, self._kinds())
                    else:
                        r["custom"], r["_adjusted"], r["_used"] = {}, set(), {}
                    if first:           # หน้าแรก = ต้นแบบ: จำรูปแบบค่าและภาพไว้เทียบ/จัดกรอบทุกหน้าถัดไป
                        ref_img = img
                        ref = {i: core.shape(v) for i, v in r["custom"].items() if str(v).strip()}
                    done += 1
                    q.put(("result", f"{fi}:{page}", r, snap))
                    q.put(("prog", done, len(pages)))
            except Exception as e:  # noqa
                q.put(("error", f"{name}: {e}"))
        q.put(("end", self.cancel, done))

    # ---- อ่านช่องที่กำหนดเองให้หน้าที่ยังไม่มีค่า (เช่น เพิ่มช่องใหม่หลัง OCR เสร็จแล้ว) ----
    def _maybe_sweep(self):
        if self.busy or not self.items or not self.custom:
            return
        ids = self._snapshot_custom()
        need = []
        for iid, it in self.items.items():
            r = it["r"]
            if r is None:
                continue
            have = r.setdefault("custom", {})
            miss = [(i, b) for i, b in ids.items() if i not in have]
            if miss:
                need.append((iid, it["path"], it["page"], miss))
        if not need:
            return
        ref = self._ref_shapes()
        need.sort(key=lambda n: (n[0] != self.cur))         # หน้าที่กำลังดูอยู่ก่อน
        kids0 = self.tree.get_children()
        need.sort(key=lambda n: n[0] != kids0[0])           # หน้าแรก (ต้นแบบ) ต้องอ่านก่อนเสมอ
        kids = self.tree.get_children()
        f0 = self.items[kids[0]]
        first_src = (kids[0], f0["path"], f0["page"])       # หน้าแรก = ต้นแบบสำหรับจัดกรอบ
        need = [n + (ref,) for n in need]
        self.cancel = False
        self._set_running(True)
        self.progress.config(value=0, maximum=len(need))
        threading.Thread(target=self._sweep, args=(need, first_src), daemon=True).start()

    def _sweep(self, need, first_src):
        q = self.q
        pr = core.PageRenderer()
        done, ok = 0, True
        try:
            q.put(("status", "กำลังโหลดโมเดล OCR…"))
            core.get_engine()
            ref_img = pr.render(first_src[1], first_src[2])
            for iid, path, page, miss, ref in need:
                if self.cancel:
                    break
                q.put(("status", f"กำลังอ่านช่องที่กำหนดเอง… หน้า {page} ({done + 1}/{len(need)})"))
                try:
                    img = pr.render(path, page)
                    kinds = self._kinds()
                    if iid == first_src[0]:
                        vals, adj, used = core.read_regions_checked(img, miss, ref, kinds=kinds)
                        for fid, v in vals.items():     # หน้าแรกเพิ่งอ่าน -> ใช้เป็นต้นแบบให้หน้าที่เหลือในรอบนี้
                            if str(v).strip():
                                for n in need:
                                    n[4][fid] = core.shape(v)
                    else:
                        vals, adj, used = core.read_regions_checked(
                            img, miss, ref, core.estimate_shift(ref_img, img), ref_img, kinds)
                    q.put(("custom", iid, vals, dict(miss), adj, used))
                except Exception as e:  # noqa
                    ok = False
                    q.put(("error", f"อ่านหน้า {page} ไม่ได้: {e}"))
                    break
                done += 1
                q.put(("prog", done, len(need)))
        except Exception as e:  # noqa
            ok = False
            q.put(("error", f"อ่านช่องที่กำหนดเองไม่ได้: {e}"))
        finally:
            pr.close()
        q.put(("sweepend", self.cancel or not ok, done))   # ผิดพลาด = ไม่วนอ่านซ้ำอัตโนมัติ

    def _apply_custom(self, iid, vals, snap, adjusted=(), used=None):
        """ใส่ค่าที่อ่านได้ให้ช่องที่ยังมีอยู่และพื้นที่ยังเหมือนตอนอ่าน (กันค่าเก่าของช่องที่เพิ่งกวาดใหม่/ลบ)"""
        it = self.items.get(iid)
        if it is None or it["r"] is None:
            return
        r = it["r"]
        cur_boxes = self._snapshot_custom()
        ok = {i: t for i, t in vals.items() if i in cur_boxes and cur_boxes[i] == snap.get(i)}
        r.setdefault("custom", {}).update(ok)
        r.setdefault("_used", {}).update({i: b for i, b in (used or {}).items() if i in ok})
        adj = r.setdefault("_adjusted", set())
        adj.difference_update(ok)
        adj.update(i for i in adjusted if i in ok)
        r.setdefault("_custom_orig", {}).update(ok)
        self._refresh_row(iid)
        if it["idx"] == 0:
            self._refresh_all_rows()
        if iid == self.cur:
            for i, t in ok.items():
                cv = self.cvars.get(i)
                if cv and not cv["value"].get().strip():   # ไม่ทับสิ่งที่ผู้ใช้กำลังพิมพ์
                    cv["value"].set(t)
                    self.form_loaded_custom[i] = t

    def _poll(self):
        try:
            while True:
                m = self.q.get_nowait()
                kind = m[0]
                if kind == "status":
                    self.status.set(m[1])
                elif kind == "preview":
                    _, iid, path, page, img = m
                    self.items[iid] = {"file": Path(path).name, "path": path, "page": page,
                                       "img": img, "r": None, "orig": None, "idx": len(self.items)}
                    self.tree.insert("", "end", iid=iid, values=self._row_values(iid), tags=self._row_tags(iid))
                    if self.cur is None:
                        self.select(iid)
                elif kind == "result":
                    _, iid, r, snap = m
                    it = self.items.get(iid)
                    if it is None:
                        continue
                    r["_edited"] = False
                    it["r"] = r
                    it["orig"] = {}
                    cur_boxes = self._snapshot_custom()
                    r["custom"] = {i: t for i, t in r.get("custom", {}).items()
                                   if i in cur_boxes and cur_boxes[i] == snap.get(i)}
                    r["_adjusted"] = {i for i in r.get("_adjusted", ()) if i in r["custom"]}
                    r["_used"] = {i: b for i, b in r.get("_used", {}).items() if i in r["custom"]}
                    r["_custom_orig"] = dict(r["custom"])
                    self._refresh_row(iid)
                    if self.items[iid]["idx"] == 0:         # หน้าแรกเสร็จ -> ตรวจหน้าอื่นที่อ่านไปแล้วด้วย
                        self._refresh_all_rows()
                    if iid == self.cur:
                        self.show_item(iid)
                elif kind == "custom":
                    self._apply_custom(m[1], m[2], m[3], m[4], m[5])
                elif kind == "prog":
                    self.progress.config(maximum=m[2], value=m[1])
                elif kind == "error":
                    self.status.set("เกิดข้อผิดพลาด")
                    messagebox.showerror("เกิดข้อผิดพลาด", m[1])
                elif kind == "end":
                    self._finish(cancelled=m[1], done=m[2])
                elif kind == "sweepend":
                    self._finish_sweep(cancelled=m[1], done=m[2])
        except queue.Empty:
            pass
        self.after(80, self._poll)

    def _finish(self, cancelled, done):
        self._set_running(False)
        if done:
            self.dirty = True
        warn = sum(1 for i, it in self.items.items() if it["r"] and self._missing(it["r"], i))
        msg = f"อ่านข้อมูล {'หยุดแล้ว' if cancelled else 'เสร็จแล้ว'} {done}/{len(self.items)} หน้า"
        if warn:
            msg += f" — มี {warn} หน้าที่ข้อมูลไม่ครบ (แถวสีเหลือง)"
        if not self.custom:
            msg = "ยังไม่มีช่องข้อมูล — กด \"✚ กวาดพื้นที่เพิ่มช่องข้อมูล\" แล้วลากครอบข้อความบนภาพ"
        self.status.set(msg if not self.custom else msg + " — ตรวจสอบแล้วกด Export Excel")
        if not cancelled:
            self.after(50, self._maybe_sweep)           # ช่องที่เพิ่มระหว่าง OCR ให้อ่านต่อ

    def _finish_sweep(self, cancelled, done):
        self._set_running(False)
        if done:
            self.dirty = True
        self.status.set(f"อ่านช่องที่กำหนดเอง {'หยุดแล้ว' if cancelled else 'เสร็จแล้ว'} {done} หน้า"
                        " — ตรวจสอบแล้วกด Export Excel")
        if not cancelled:
            self.after(50, self._maybe_sweep)           # เผื่อมีการกวาดใหม่ระหว่างที่อ่านอยู่

    # ================= ตาราง =================
    def _problems(self, r, first):
        """{id ช่อง: 'empty' | 'mismatch'} : ว่าง หรือรูปแบบไม่ตรงกับหน้าแรก (ค่าที่ผู้ใช้แก้ด้วยมือถือว่าถูกต้อง)"""
        cv = r.get("custom") or {}
        co = r.get("_custom_orig", {})
        ref = self._ref_shapes()
        out = {}
        for f in self.custom:
            i = f["id"]
            v = str(cv.get(i, "")).strip()
            if i not in cv:
                continue                                # ยังไม่ได้อ่าน
            if not v:
                out[i] = "empty"
            elif not first and i in ref and core.shape(v) != ref[i] and v == str(co.get(i, "")).strip():
                out[i] = "mismatch"
        return out

    def _is_first(self, iid):
        kids = self.tree.get_children()
        return bool(kids) and kids[0] == iid

    def _missing(self, r, iid=None):
        """ชื่อช่องที่มีปัญหา (ว่าง/รูปแบบไม่ตรงหน้าแรก) ของหน้านั้น"""
        pb = self._problems(r, self._is_first(iid) if iid else r is self._first_r())
        r["_flags"] = {i for i, k in pb.items() if k == "mismatch"}
        return [f["title"] or "(ไม่มีหัวข้อ)" for f in self.custom if f["id"] in pb]

    def _first_r(self):
        kids = self.tree.get_children()
        return self.items[kids[0]]["r"] if kids else None

    def _refresh_all_rows(self):
        for iid in self.tree.get_children():
            self._refresh_row(iid)

    @staticmethod
    def _is_edited(it):
        r = it["r"]
        if r is None:
            return False
        co = r.get("_custom_orig", {})
        return any(t != co.get(i, "") for i, t in r.get("custom", {}).items())

    def _row_values(self, iid):
        it = self.items[iid]
        r = it["r"]
        n = len(self.custom)
        if r is None:
            return [it["file"], it["page"]] + [""] * n + ["⏳ รออ่าน"]
        miss = self._missing(r, iid)
        if not self.custom:
            state = "— ยังไม่มีช่อง"
        elif r.get("_edited"):
            state = "✎ แก้ไขแล้ว" + (f" (ขาด {len(miss)})" if miss else "")
        elif miss:
            state = f"⚠ ตรวจสอบ {len(miss)} ช่อง"
        elif r.get("_adjusted"):
            state = "↻ ปรับอัตโนมัติ"
        else:
            state = "✔ ครบ"
        cv = r.get("custom") or {}
        return [it["file"], it["page"]] + [cv.get(f["id"], "") for f in self.custom] + [state]

    def _row_tags(self, iid):
        """แต่ละแถวมีสีพื้นแค่ tag เดียว: สถานะ + คู่/คี่ (หรือ hover ถ้าเมาส์ชี้อยู่)"""
        it = self.items[iid]
        r = it["r"]
        if r is None:
            kind = "pending"
        elif self.custom and self._missing(r, iid):
            kind = "warn"
        elif r.get("_edited"):
            kind = "edited"
        else:
            kind = "normal"
        bg = "hover" if iid == self._hover else f"{kind}{it['idx'] % 2}"
        return (bg, "grey") if kind == "pending" else (bg,)

    def _refresh_row(self, iid):
        self.tree.item(iid, values=self._row_values(iid), tags=self._row_tags(iid))

    def _on_tree_motion(self, e):
        self._set_hover(self.tree.identify_row(e.y) or None)

    def _set_hover(self, iid):
        if iid == self._hover:
            return
        old, self._hover = self._hover, iid
        for x in (old, iid):
            if x and self.tree.exists(x):
                self.tree.item(x, tags=self._row_tags(x))

    # ================= ขนาดตัวอักษร =================
    def _apply_font_size(self):
        fs = self.font_size
        self.data_font.configure(size=fs)
        self.head_font.configure(size=fs)
        self.entry_font.configure(size=fs + 1)
        self.style.configure("Treeview", font=self.data_font, rowheight=self.data_font.metrics("linespace") + 14)
        self.style.configure("Treeview.Heading", font=self.head_font)

    def change_font(self, delta):
        self.font_size = max(FONT_MIN, min(FONT_MAX, self.font_size + delta))
        self.font_lbl.set(str(self.font_size))
        self._apply_font_size()
        self._save_settings()

    def _load_settings(self):
        try:
            return json.loads(SETTINGS.read_text(encoding="utf8"))
        except Exception:  # noqa  ไม่มีไฟล์/อ่านไม่ได้ -> ใช้ค่าเริ่มต้น
            return {}

    def _save_settings(self):
        try:
            SETTINGS.parent.mkdir(parents=True, exist_ok=True)
            SETTINGS.write_text(json.dumps({"font_size": self.font_size,
                                            "show_labels": bool(self.show_labels.get())}), encoding="utf8")
        except Exception:  # noqa  บันทึกไม่ได้ก็ใช้งานต่อได้
            pass

    def select(self, iid):
        self.tree.selection_set(iid)
        self.tree.focus(iid)
        self.tree.see(iid)

    def _on_select(self, _event=None):
        sel = self.tree.selection()
        if not sel or sel[0] == self.cur:
            return
        if not self.commit_form():          # ค่าที่แก้ไม่ถูกต้อง -> อยู่หน้าเดิม
            self.tree.selection_set(self.cur)
            return
        self.cur = sel[0]
        self.show_item(self.cur)

    def step(self, delta):
        kids = self.tree.get_children()
        if not kids:
            return
        i = kids.index(self.cur) if self.cur in kids else -delta
        j = max(0, min(len(kids) - 1, i + delta))
        if kids[j] != self.cur:
            self.select(kids[j])

    def show_item(self, iid):
        it = self.items[iid]
        kids = self.tree.get_children()
        self.page_lbl.set(f"{it['file']}  —  หน้า {it['page']}   ({kids.index(iid) + 1}/{len(kids)})")
        self._load_form(it)
        self.render_canvas()

    # ================= ฟอร์มแก้ไข =================
    def _set_form_state(self, enabled):
        st = "normal" if enabled else "disabled"
        for cv in self.cvars.values():
            cv["value_entry"].config(state=st)
        for b in (self.btn_save, self.btn_save_next, self.btn_revert):
            b.config(state=st)

    def _load_form(self, it):
        r = it["r"] if it else None
        cvals = (r.get("custom") or {}) if r else {}
        for f in self.custom:
            cv = self.cvars.get(f["id"])
            if cv:
                cv["value"].set(cvals.get(f["id"], ""))
        self.form_loaded_custom = {i: cv["value"].get() for i, cv in self.cvars.items()}
        self._set_form_state(r is not None)
        pb = self._problems(r, r is self._first_r()) if r else {}
        for i, cv in self.cvars.items():
            if i in pb:
                cv["mark"].config(text="⚠", fg="#c0392b")
            elif r and i in r.get("_adjusted", ()):
                cv["mark"].config(text="↻", fg="#d35400")
            else:
                cv["mark"].config(text="✔" if r and str(cvals.get(i, "")).strip() else "", fg="#1e8449")
        if it is None:
            self.info.set("")
        elif r is None:
            self.info.set("หน้านี้ยังไม่ได้ OCR — รอสักครู่")
        else:
            miss = self._missing(r)
            parts = ([f"ตรวจสอบ: {', '.join(miss)} (ว่าง/รูปแบบไม่ตรงหน้าแรก)"] if miss else
                     ["ตรงกับหน้าแรกทุกช่อง"]) if self.custom else [
                "ยังไม่มีช่องข้อมูล — กวาดพื้นที่บนภาพเพื่อเพิ่ม"]
            adj = [f["title"] for f in self.custom if f["id"] in r.get("_adjusted", ())]
            if adj:
                parts.append(f"ปรับตำแหน่งอัตโนมัติ (↻): {', '.join(adj)}")
            if r.get("_edited"):
                parts.append("มีการแก้ไขด้วยมือ")
            self.info.set(" • ".join(parts))

    def commit_form(self):
        """บันทึกค่าในฟอร์มลงข้อมูลของหน้าที่แสดงอยู่ คืน False ถ้าค่าไม่ถูกต้อง"""
        it = self.items.get(self.cur)
        if not it or it["r"] is None:
            return True
        cvals = {i: cv["value"].get().strip() for i, cv in self.cvars.items()}
        loaded_c = {i: v.strip() for i, v in self.form_loaded_custom.items()}
        if cvals == loaded_c:
            return True
        r = it["r"]
        rc = r.setdefault("custom", {})
        for i, v in cvals.items():       # ไม่เขียนค่าว่างทับช่องที่ยังไม่ได้อ่าน (จะได้ไม่ข้ามการอ่าน)
            if v != loaded_c.get(i, "") or i in rc:
                rc[i] = v
        r["_edited"] = self._is_edited(it)
        self.dirty = True
        self._refresh_row(self.cur)
        if it["idx"] == 0:
            self._refresh_all_rows()        # แก้ค่าหน้าแรก = เปลี่ยนต้นแบบ -> ตรวจทุกหน้าใหม่
        self._load_form(it)
        return True

    def save(self):
        if self.commit_form():
            self.status.set(f"บันทึกหน้า {self.items[self.cur]['page']} แล้ว" if self.cur else "")

    def save_next(self):
        if self.commit_form():
            self.step(1)

    def revert(self):
        it = self.items.get(self.cur)
        if not it or it["r"] is None:
            return
        it["r"]["custom"] = dict(it["r"].get("_custom_orig", {}))
        it["r"]["_edited"] = False
        self._refresh_row(self.cur)
        self._load_form(it)
        self.render_canvas()

    # ================= ภาพตัวอย่างฝั่งซ้าย =================
    def set_zoom(self, z):
        self.zoom = max(0.5, min(4.0, z))
        self.zoom_lbl.set(f"{round(self.zoom * 100)}%")
        self.render_canvas()

    def _on_canvas_resize(self, _e):
        if self._resize_job:
            self.after_cancel(self._resize_job)
        self._resize_job = self.after(120, self.render_canvas)

    def _on_wheel(self, e):
        step = -1 if e.delta > 0 else 1
        if e.state & 0x0004:  # Ctrl + ล้อเมาส์ = ซูม
            self.set_zoom(self.zoom * (1.1 if step < 0 else 1 / 1.1))
        else:
            self.canvas.yview_scroll(step * 3, "units")

    def _label_box(self, c, x1, y0, y1, text, color, tag, x0=None):
        """ป้ายหัวข้อไว้ท้ายกรอบ (ด้านขวา กึ่งกลางแนวตั้ง) ไม่ทับข้อความในกรอบหรือบรรทัดถัดไป"""
        t = c.create_text(x1 + 8, (y0 + y1) / 2, anchor="w", text="◀ " + text, fill="white",
                          font=(FONT, UI - 1, "bold"), tags=tag)
        bb = c.bbox(t)
        if self._geom and bb[2] > self._geom[0] + self._geom[2] and x0 is not None:   # ล้นขอบขวาของภาพ -> ไว้ด้านซ้ายแทน
            c.itemconfigure(t, text=text + " ▶", anchor="e")
            c.coords(t, x0 - 8, (y0 + y1) / 2)
            bb = c.bbox(t)
        c.tag_lower(c.create_rectangle(bb[0] - 3, bb[1], bb[2] + 3, bb[3], fill=color, outline="", tags=tag), t)

    def render_canvas(self, scroll_to=None):
        c = self.canvas
        c.delete("all")
        self._drag_id = None
        cw, ch = max(c.winfo_width(), 100), max(c.winfo_height(), 100)
        it = self.items.get(self.cur)
        if it is None:
            self._geom = None
            c.create_text(cw // 2, ch // 2 - 30, text="📄", fill=C["muted"], font=(FONT, 48))
            c.create_text(cw // 2, ch // 2 + 40, text=PLACEHOLDER, fill="#475569", font=(FONT, 15), justify="center")
            c.configure(scrollregion=(0, 0, cw, ch))
            return
        img, m = it["img"], 10
        dw = max(100, int((cw - 2 * m) * self.zoom))
        dh = int(img.height * dw / img.width)
        if self._img_cache[:2] != (self.cur, dw):
            self._img_cache = (self.cur, dw, ImageTk.PhotoImage(img.resize((dw, dh), Image.BILINEAR)))
        self._photo = self._img_cache[2]
        x_off = max(m, (cw - dw) // 2)
        self._geom = (x_off, m, dw, dh)
        c.create_rectangle(x_off + 3, m + 3, x_off + dw + 3, m + dh + 3, fill="#b9c1cd", outline="")
        c.create_image(x_off, m, anchor="nw", image=self._photo)
        target_y = None
        # ช่องข้อมูล: กรอบเส้นประ (แสดงทุกหน้า เพราะพื้นที่เดียวกันใช้กับทุกหน้า)
        for f in self.custom:
            x, y, w, h = ((it["r"] or {}).get("_used") or {}).get(f["id"]) or f["box"]   # กรอบที่ปรับให้ตรงหน้านี้
            x0, y0 = x_off + x * dw - 3, m + y * dh - 3
            x1, y1 = x_off + (x + w) * dw + 3, m + (y + h) * dh + 3
            sel = f["id"] == self.sel_custom
            tag = f"cbox_{f['id']}"
            c.create_rectangle(x0, y0, x1, y1, outline=f["color"], width=4 if sel else 2, dash=(7, 3), tags=tag)
            if self.show_labels.get():
                self._label_box(c, x1, y0, y1, f["title"] or "(ไม่มีหัวข้อ)", f["color"], tag, x0)
            c.tag_bind(tag, "<Button-1>", lambda e, fid=f["id"]: (not self.draw_mode.get()) and self._select_custom(fid))
            if f["id"] == scroll_to:
                target_y = y0
        total_h = dh + 2 * m
        c.configure(scrollregion=(0, 0, max(cw, dw + 2 * m), total_h))
        if target_y is not None and total_h > ch:
            c.yview_moveto(max(0.0, (target_y - ch / 3) / total_h))

    # ================= Export =================
    def export(self):
        if self.busy:
            messagebox.showinfo("กำลังทำงาน", "รอให้ OCR เสร็จ หรือกด \"หยุด\" ก่อน Export")
            return
        if not self.custom:
            messagebox.showinfo("ยังไม่มีช่องข้อมูล", "กรุณากวาดพื้นที่เพิ่มช่องข้อมูลอย่างน้อย 1 ช่องก่อน Export")
            return
        if not self.commit_form() or not self._validate_titles():
            return
        rows = [(self.items[i]["page"], self.items[i]["r"]) for i in self.tree.get_children()
                if self.items[i]["r"] is not None]
        if not rows:
            messagebox.showinfo("ไม่มีข้อมูล", "ยังไม่มีหน้าที่ OCR เสร็จ")
            return
        for i in self.tree.get_children():          # คำนวณธงรูปแบบไม่ตรงให้ทุกหน้าก่อนเขียน Excel
            if self.items[i]["r"] is not None:
                self._missing(self.items[i]["r"], i)
        first = Path(self.files[0])
        if len(self.files) == 1:
            name = first.with_suffix(".xlsx").name
        else:
            name = f"รวมใบเสร็จ_{len(self.files)}ไฟล์_{datetime.now():%Y%m%d_%H%M%S}.xlsx"
        path = filedialog.asksaveasfilename(title="บันทึกไฟล์ Excel", defaultextension=".xlsx",
                                            initialdir=str(first.parent), initialfile=name,
                                            filetypes=[("Excel", "*.xlsx")])
        if not path:
            return
        try:
            core.write_excel_custom(rows, path, [(f["id"], f["title"].strip()) for f in self.custom])
        except PermissionError:
            messagebox.showerror("บันทึกไม่ได้", f"ไฟล์ '{Path(path).name}' เปิดค้างอยู่ใน Excel\nกรุณาปิดไฟล์ก่อนแล้วลองใหม่")
            return
        except Exception as e:  # noqa
            messagebox.showerror("บันทึกไม่ได้", str(e))
            return
        self.last_xlsx, self.dirty = os.path.normpath(os.path.abspath(path)), False
        name = Path(self.last_xlsx).name
        self.btn_xlsx.config(state="normal", text="📄 เปิด " + (name if len(name) <= 32 else name[:29] + "…"))
        self.btn_folder.config(state="normal")
        skipped = len(self.items) - len(rows)
        msg = f"Export แล้ว {len(rows)} หน้า → {Path(path).name}"
        if skipped:
            msg += f" (ข้ามหน้าที่ยังไม่ได้ OCR {skipped} หน้า)"
        self.status.set(msg)
        if messagebox.askyesno("Export สำเร็จ", msg + f"\n\n{self.last_xlsx}\n\nเปิดไฟล์ Excel เลยหรือไม่?"):
            self.open_xlsx()

    def open_xlsx(self):
        """เปิดไฟล์ Excel ที่ export ล่าสุด (ไฟล์เดียวกับที่บันทึกไว้)"""
        self._open_result(select=False)

    def open_folder(self):
        """เปิดโฟลเดอร์และเลือกไฟล์ Excel ที่ export ล่าสุดให้"""
        self._open_result(select=True)

    def _open_result(self, select):
        if not self.last_xlsx:
            return
        if not os.path.exists(self.last_xlsx):
            messagebox.showerror("ไม่พบไฟล์", f"ไม่พบไฟล์ที่ export ไว้:\n{self.last_xlsx}\n(อาจถูกย้ายหรือลบ)")
            return
        try:
            _open(self.last_xlsx, select=select)
        except Exception as e:  # noqa
            messagebox.showerror("เปิดไฟล์ไม่ได้", f"{self.last_xlsx}\n\n{e}")

    def on_close(self):
        if self.busy and not messagebox.askyesno("กำลังทำงาน", "กำลังประมวลผลอยู่ ต้องการปิดโปรแกรมหรือไม่?"):
            return
        if not self.busy and not self._confirm_discard("ปิดโปรแกรม"):
            return
        if self.filters_dirty:
            ans = messagebox.askyesnocancel("ตัวกรองยังไม่ได้บันทึก",
                                            "ช่องที่กำหนดเอง (ตัวกรอง) มีการเปลี่ยนแปลงที่ยังไม่ได้บันทึก\n"
                                            "ต้องการบันทึกไว้ใช้ครั้งต่อไปก่อนปิดหรือไม่?")
            if ans is None:
                return
            if ans and not self.save_filters():
                return
        self.cancel = True
        self.destroy()


if __name__ == "__main__":
    App().mainloop()
