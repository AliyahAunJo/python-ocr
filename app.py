"""โปรแกรมดึงข้อมูลใบเสร็จรับเงินจาก PDF -> ตรวจสอบ/แก้ไข -> Export Excel

ซ้าย : ภาพหน้า PDF พร้อมกรอบสีตรงจุดที่ OCR อ่านแต่ละช่อง
ขวา  : ตารางข้อมูลทุกหน้า + ฟอร์มแก้ไขหน้าที่เลือก
ตรวจสอบ/แก้ไขให้เรียบร้อยแล้วค่อยกด "Export Excel"
"""
import json
import os
import queue
import subprocess
import sys
import threading
import tkinter as tk
import tkinter.font as tkfont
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

FONT = "Tahoma" if sys.platform.startswith("win") else "Helvetica"
PREVIEW_DPI = 110          # ความละเอียดภาพตัวอย่างฝั่งซ้าย (OCR ใช้ 200 dpi แยกต่างหาก)
FIELD_KEYS = [k for k, _ in core.FIELDS]
LABELS = dict(core.FIELDS)
COLORS = {"delivery_date": "#e67e22", "receipt_date": "#8e44ad", "doc_no": "#2471a3",
          "payer": "#1e8449", "amount": "#c0392b"}
# สีพื้นแถว (สลับสีคู่/คี่) และแถบสีตอนเอาเมาส์ชี้
ROW_BG = {"normal": ("#ffffff", "#eef3fa"), "warn": ("#fff2cc", "#ffe8a3"),
          "edited": ("#e2f0d9", "#d0e6c1"), "pending": ("#ffffff", "#f4f4f4")}
HOVER_BG = "#bcd7f5"
FONT_MIN, FONT_MAX = 8, 22
SETTINGS = Path(os.environ.get("APPDATA") or Path.home()) / "ReceiptOCR" / "settings.json"
PLACEHOLDER = "ลากไฟล์ PDF มาวางที่นี่\nหรือกดปุ่ม \"เปิด PDF\"" if HAS_DND else "กดปุ่ม \"เปิด PDF\" เพื่อเริ่ม"


def fmt(key, value):
    """แปลงค่าเป็นข้อความสำหรับแสดงผล"""
    if value in (None, ""):
        return ""
    return f"{value:,.2f}" if key == "amount" else str(value)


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
        self.title("ดึงข้อมูลใบเสร็จรับเงิน PDF → ตรวจสอบ → Excel")
        self.geometry("1400x840")
        self.minsize(1100, 640)
        self.option_add("*Font", (FONT, 10))
        size = self._load_settings().get("font_size", 10)
        self.font_size = size if isinstance(size, int) and FONT_MIN <= size <= FONT_MAX else 10
        # ฟอนต์ของข้อมูลที่อ่านได้ (ตาราง + ฟอร์ม) ปรับขนาดได้ด้วยปุ่ม A− / A+
        self.data_font = tkfont.Font(self, family=FONT, size=self.font_size)
        self.head_font = tkfont.Font(self, family=FONT, size=self.font_size, weight="bold")
        self.entry_font = tkfont.Font(self, family=FONT, size=self.font_size + 1)
        self.style = ttk.Style(self)
        self.style.configure("Big.TButton", font=(FONT, 11, "bold"), padding=(10, 4))
        self._apply_font_size()
        self._hover = None

        self.q = queue.Queue()
        self.items = {}          # iid -> {"file", "path", "page", "img", "r", "orig"}
        self.files = []
        self.cur = None          # iid ของหน้าที่แสดงอยู่
        self.zoom = 1.0          # 1.0 = พอดีความกว้าง
        self.focus_field = None
        self.form_loaded = {}
        self.busy = False
        self.cancel = False
        self.dirty = False       # มีข้อมูลที่ยังไม่ได้ export
        self.last_xlsx = None
        self._photo = None
        self._img_cache = (None, None, None)
        self._resize_job = None

        self._build()
        self.protocol("WM_DELETE_WINDOW", self.on_close)
        self.after(100, self._poll)
        self.after(150, self.render_canvas)

    # ================= UI =================
    def _build(self):
        # ---- แถบเครื่องมือ ----
        bar = ttk.Frame(self, padding=(10, 8, 10, 4))
        bar.pack(fill="x")
        self.btn_open = ttk.Button(bar, text="📂 เปิด PDF…", style="Big.TButton", command=self.choose)
        self.btn_open.pack(side="left")
        self.btn_stop = ttk.Button(bar, text="■ หยุด OCR", command=self.stop, state="disabled")
        self.btn_stop.pack(side="left", padx=(6, 0))
        ttk.Separator(bar, orient="vertical").pack(side="left", fill="y", padx=10)
        self.btn_export = ttk.Button(bar, text="💾 Export Excel", style="Big.TButton",
                                     command=self.export, state="disabled")
        self.btn_export.pack(side="left")
        self.btn_xlsx = ttk.Button(bar, text="📄 เปิดไฟล์ Excel", command=self.open_xlsx, state="disabled")
        self.btn_xlsx.pack(side="left", padx=(6, 0))
        self.btn_folder = ttk.Button(bar, text="📁 เปิดโฟลเดอร์", command=self.open_folder, state="disabled")
        self.btn_folder.pack(side="left", padx=(6, 0))
        self.status = tk.StringVar(value="พร้อมใช้งาน")
        ttk.Label(bar, textvariable=self.status, foreground="#1f4e78").pack(side="right")
        self.progress = ttk.Progressbar(self, mode="determinate")
        self.progress.pack(fill="x", padx=10)

        paned = ttk.Panedwindow(self, orient="horizontal")
        paned.pack(fill="both", expand=True, padx=10, pady=8)
        left = ttk.Frame(paned)
        right = ttk.Frame(paned)
        paned.add(left, weight=3)
        paned.add(right, weight=2)
        self._build_left(left)
        self._build_right(right)

        for key, fn in (("<Control-o>", self.choose), ("<Control-s>", self.export),
                        ("<Control-equal>", lambda: self.change_font(1)), ("<Control-plus>", lambda: self.change_font(1)),
                        ("<Control-minus>", lambda: self.change_font(-1)),
                        ("<Prior>", lambda: self.step(-1)), ("<Next>", lambda: self.step(1))):
            self.bind(key, lambda e, fn=fn: (fn(), "break")[1])
        if HAS_DND:
            for w in (self, self.canvas, self.tree):
                w.drop_target_register(DND_FILES)
                w.dnd_bind("<<Drop>>", self._on_drop)

    def _build_left(self, left):
        nav = ttk.Frame(left)
        nav.pack(fill="x", pady=(0, 4))
        ttk.Button(nav, text="◀ หน้าก่อน", command=lambda: self.step(-1)).pack(side="left")
        ttk.Button(nav, text="หน้าถัดไป ▶", command=lambda: self.step(1)).pack(side="left", padx=(4, 0))
        self.page_lbl = tk.StringVar(value="")
        ttk.Label(nav, textvariable=self.page_lbl, font=(FONT, 10, "bold")).pack(side="left", padx=10)
        ttk.Button(nav, text="พอดีหน้าจอ", command=lambda: self.set_zoom(1.0)).pack(side="right")
        ttk.Button(nav, text="+", width=3, command=lambda: self.set_zoom(self.zoom * 1.25)).pack(side="right", padx=2)
        self.zoom_lbl = tk.StringVar(value="100%")
        ttk.Label(nav, textvariable=self.zoom_lbl, width=6, anchor="center").pack(side="right")
        ttk.Button(nav, text="−", width=3, command=lambda: self.set_zoom(self.zoom / 1.25)).pack(side="right", padx=2)

        box = ttk.Frame(left)
        box.pack(fill="both", expand=True)
        self.canvas = tk.Canvas(box, bg="#8a8f98", highlightthickness=0)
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

        legend = ttk.Frame(left)
        legend.pack(fill="x", pady=(4, 0))
        ttk.Label(legend, text="กรอบสี = ตำแหน่งที่อ่านได้:").pack(side="left")
        for k in FIELD_KEYS:
            tk.Label(legend, text=f" {LABELS[k]} ", bg=COLORS[k], fg="white",
                     font=(FONT, 9, "bold")).pack(side="left", padx=2)

    def _build_right(self, right):
        head = ttk.Frame(right)
        head.pack(fill="x")
        ttk.Label(head, text="ข้อมูลที่อ่านได้ — คลิกแถวเพื่อดูภาพและแก้ไข",
                  font=(FONT, 11, "bold")).pack(side="left")
        ttk.Button(head, text="A+", width=4, command=lambda: self.change_font(1)).pack(side="right")
        self.font_lbl = tk.StringVar(value=str(self.font_size))
        ttk.Label(head, textvariable=self.font_lbl, width=3, anchor="center").pack(side="right")
        ttk.Button(head, text="A−", width=4, command=lambda: self.change_font(-1)).pack(side="right")
        ttk.Label(head, text="ขนาดตัวอักษร:").pack(side="right", padx=(0, 4))
        tbox = ttk.Frame(right)
        tbox.pack(fill="both", expand=True, pady=(4, 6))
        cols = ["file", "page"] + FIELD_KEYS + ["state"]
        self.tree = ttk.Treeview(tbox, columns=cols, show="headings", selectmode="browse")
        heads = {"file": ("ชื่อไฟล์", 120, "w"), "page": ("หน้า", 44, "center"), "state": ("สถานะ", 110, "w"),
                 "delivery_date": (None, 96, "w"), "receipt_date": (None, 96, "w"), "doc_no": (None, 96, "w"),
                 "payer": (None, 110, "w"), "amount": (None, 86, "e")}
        for c in cols:
            text, width, anchor = heads[c]
            self.tree.heading(c, text=text or LABELS[c])
            self.tree.column(c, width=width, minwidth=40, anchor=anchor, stretch=c in ("payer", "file"))
        for kind, (even, odd) in ROW_BG.items():
            self.tree.tag_configure(f"{kind}0", background=even)
            self.tree.tag_configure(f"{kind}1", background=odd)
        self.tree.tag_configure("grey", foreground="#888888")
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

        form = ttk.LabelFrame(right, text=" ตรวจสอบ / แก้ไขหน้าที่เลือก ", padding=10)
        form.pack(fill="x")
        self.vars, self.entries = {}, {}
        for i, k in enumerate(FIELD_KEYS):
            tk.Label(form, bg=COLORS[k], width=2).grid(row=i, column=0, sticky="ns", pady=3)
            ttk.Label(form, text=LABELS[k], font=self.data_font).grid(row=i, column=1, sticky="w", padx=(6, 10))
            v = tk.StringVar()
            e = ttk.Entry(form, textvariable=v, font=self.entry_font)
            e.grid(row=i, column=2, sticky="ew", pady=3)
            e.bind("<Return>", lambda ev: self.save())
            e.bind("<FocusIn>", lambda ev, k=k: self._on_field_focus(k))
            self.vars[k], self.entries[k] = v, e
        form.columnconfigure(2, weight=1)
        self.info = tk.StringVar(value="")
        ttk.Label(form, textvariable=self.info, foreground="#555555", font=self.data_font).grid(
            row=len(FIELD_KEYS), column=0, columnspan=3, sticky="w", pady=(6, 4))
        btns = ttk.Frame(form)
        btns.grid(row=len(FIELD_KEYS) + 1, column=0, columnspan=3, sticky="ew")
        self.btn_save = ttk.Button(btns, text="✔ บันทึก (Enter)", command=self.save)
        self.btn_save.pack(side="left")
        self.btn_save_next = ttk.Button(btns, text="บันทึกแล้วไปหน้าถัดไป ▶", command=self.save_next)
        self.btn_save_next.pack(side="left", padx=6)
        self.btn_revert = ttk.Button(btns, text="↺ คืนค่าที่ OCR อ่านได้", command=self.revert)
        self.btn_revert.pack(side="right")
        self._set_form_state(False)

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
            messagebox.showinfo("กำลังทำงาน", "รอให้ OCR ชุดปัจจุบันเสร็จ หรือกด \"หยุด OCR\" ก่อน")
        elif self._confirm_discard():
            self.start(files)

    def _confirm_discard(self, action="เปิดไฟล์ใหม่"):
        if not (self.dirty and self.items):
            return True
        return messagebox.askyesno("ยังไม่ได้ Export",
                                   f"ข้อมูลชุดปัจจุบันยังไม่ได้ Export เป็น Excel\nต้องการ{action}และทิ้งข้อมูลเดิมหรือไม่?")

    def start(self, files):
        self.files = files
        self.items.clear()
        self.tree.delete(*self.tree.get_children())
        self.cur, self.focus_field, self.form_loaded = None, None, {}
        self._img_cache = (None, None, None)
        self.dirty, self.last_xlsx, self._hover = False, None, None
        self.btn_xlsx.config(text="📄 เปิดไฟล์ Excel")
        self._load_form(None)
        self.render_canvas()
        self.busy, self.cancel = True, False
        self.btn_open.config(state="disabled")
        self.btn_stop.config(state="normal")
        for b in (self.btn_export, self.btn_xlsx, self.btn_folder):
            b.config(state="disabled")
        self.progress.config(value=0, maximum=1)
        threading.Thread(target=self._work, args=(files,), daemon=True).start()

    def stop(self):
        self.cancel = True
        self.status.set("กำลังหยุด… (รอหน้าปัจจุบันเสร็จ)")

    def _work(self, files):
        """เธรดแยก: (1) เรนเดอร์ภาพตัวอย่างทุกหน้าให้ดูได้ทันที (2) OCR ทีละหน้า"""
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
            q.put(("status", "กำลังโหลดโมเดล OCR…"))
            core.get_engine()
        except Exception as e:  # noqa
            q.put(("error", f"โหลดโมเดล OCR ไม่ได้: {e}"))
            q.put(("end", False, 0))
            return
        done = 0
        for fi, f in enumerate(files):
            if self.cancel:
                break
            name = Path(f).name
            try:
                for page, n, img in core.render_pages(f):
                    if self.cancel:
                        break
                    q.put(("status", f"กำลัง OCR {name} หน้า {page}/{n}"))
                    r = core.parse_page(core.ocr_image(img))
                    r["file"] = name
                    done += 1
                    q.put(("result", f"{fi}:{page}", r))
                    q.put(("prog", done, len(pages)))
            except Exception as e:  # noqa
                q.put(("error", f"{name}: {e}"))
        q.put(("end", self.cancel, done))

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
                    _, iid, r = m
                    it = self.items.get(iid)
                    if it is None:
                        continue
                    it["r"] = r
                    it["orig"] = {k: r[k] for k in FIELD_KEYS}
                    self._refresh_row(iid)
                    if iid == self.cur:
                        self.show_item(iid)
                elif kind == "prog":
                    self.progress.config(maximum=m[2], value=m[1])
                elif kind == "error":
                    self.status.set("เกิดข้อผิดพลาด")
                    messagebox.showerror("เกิดข้อผิดพลาด", m[1])
                elif kind == "end":
                    self._finish(cancelled=m[1], done=m[2])
        except queue.Empty:
            pass
        self.after(80, self._poll)

    def _finish(self, cancelled, done):
        self.busy = False
        self.btn_open.config(state="normal")
        self.btn_stop.config(state="disabled")
        if done:
            self.dirty = True
            self.btn_export.config(state="normal")
        warn = sum(1 for it in self.items.values() if it["r"] and self._missing(it["r"]))
        msg = f"OCR {'หยุดแล้ว' if cancelled else 'เสร็จแล้ว'} {done}/{len(self.items)} หน้า"
        if warn:
            msg += f" — มี {warn} หน้าที่ข้อมูลไม่ครบ (แถวสีเหลือง)"
        self.status.set(msg + " — ตรวจสอบแล้วกด Export Excel")

    # ================= ตาราง =================
    @staticmethod
    def _missing(r):
        return [LABELS[k] for k in FIELD_KEYS if r[k] in ("", None)]

    def _row_values(self, iid):
        it = self.items[iid]
        r = it["r"]
        if r is None:
            return [it["file"], it["page"]] + [""] * len(FIELD_KEYS) + ["⏳ รอ OCR"]
        miss = self._missing(r)
        if r.get("_edited"):
            state = "✎ แก้ไขแล้ว" + (f" (ขาด {len(miss)})" if miss else "")
        elif miss:
            state = f"⚠ ไม่พบ {len(miss)} ช่อง"
        else:
            state = "✔ ครบ"
        return [it["file"], it["page"]] + [fmt(k, r[k]) for k in FIELD_KEYS] + [state]

    def _row_tags(self, iid):
        """แต่ละแถวมีสีพื้นแค่ tag เดียว: สถานะ + คู่/คี่ (หรือ hover ถ้าเมาส์ชี้อยู่)"""
        it = self.items[iid]
        r = it["r"]
        if r is None:
            kind = "pending"
        elif self._missing(r):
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
        self.style.configure("Treeview", font=self.data_font, rowheight=self.data_font.metrics("linespace") + 10)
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
            SETTINGS.write_text(json.dumps({"font_size": self.font_size}), encoding="utf8")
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
        self.focus_field = None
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
        for e in self.entries.values():
            e.config(state=st)
        for b in (self.btn_save, self.btn_save_next, self.btn_revert):
            b.config(state=st)

    def _load_form(self, it):
        r = it["r"] if it else None
        for k in FIELD_KEYS:
            self.vars[k].set(fmt(k, r[k]) if r else "")
        self.form_loaded = {k: self.vars[k].get() for k in FIELD_KEYS}
        self._set_form_state(r is not None)
        if it is None:
            self.info.set("")
        elif r is None:
            self.info.set("หน้านี้ยังไม่ได้ OCR — รอสักครู่")
        else:
            miss = self._missing(r)
            parts = [f"ไม่พบ: {', '.join(miss)} (ช่องที่ไม่พบจะไม่มีกรอบบนภาพ)"] if miss else ["อ่านครบทุกช่อง"]
            if r.get("_edited"):
                parts.append("มีการแก้ไขด้วยมือ")
            self.info.set(" • ".join(parts))

    def commit_form(self):
        """บันทึกค่าในฟอร์มลงข้อมูลของหน้าที่แสดงอยู่ คืน False ถ้าค่าไม่ถูกต้อง"""
        it = self.items.get(self.cur)
        if not it or it["r"] is None:
            return True
        vals = {k: self.vars[k].get().strip() for k in FIELD_KEYS}
        if vals == self.form_loaded:
            return True
        amount = vals["amount"].replace(",", "").replace(" ", "")
        try:
            amount = float(amount) if amount else None
        except ValueError:
            messagebox.showerror("จำนวนเงินไม่ถูกต้อง", f"\"{vals['amount']}\" ไม่ใช่ตัวเลข\nเช่น 8700 หรือ 8,700.00")
            self.entries["amount"].focus_set()
            return False
        r = it["r"]
        for k in FIELD_KEYS:
            r[k] = amount if k == "amount" else vals[k]
        r["_edited"] = any(r[k] != it["orig"][k] for k in FIELD_KEYS)
        self.dirty = True
        self._refresh_row(self.cur)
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
        if not it or not it["orig"]:
            return
        it["r"].update(it["orig"])
        it["r"]["_edited"] = False
        self._refresh_row(self.cur)
        self._load_form(it)
        self.render_canvas()

    def _on_field_focus(self, key):
        self.focus_field = key
        self.render_canvas(scroll_to=key)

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

    def render_canvas(self, scroll_to=None):
        c = self.canvas
        c.delete("all")
        cw, ch = max(c.winfo_width(), 100), max(c.winfo_height(), 100)
        it = self.items.get(self.cur)
        if it is None:
            c.create_text(cw // 2, ch // 2, text=PLACEHOLDER, fill="white", font=(FONT, 16), justify="center")
            c.configure(scrollregion=(0, 0, cw, ch))
            return
        img, m = it["img"], 10
        dw = max(100, int((cw - 2 * m) * self.zoom))
        dh = int(img.height * dw / img.width)
        if self._img_cache[:2] != (self.cur, dw):
            self._img_cache = (self.cur, dw, ImageTk.PhotoImage(img.resize((dw, dh), Image.BILINEAR)))
        self._photo = self._img_cache[2]
        x_off = max(m, (cw - dw) // 2)
        c.create_rectangle(x_off + 3, m + 3, x_off + dw + 3, m + dh + 3, fill="#5d626b", outline="")
        c.create_image(x_off, m, anchor="nw", image=self._photo)
        target_y = None
        r = it["r"]
        if r:
            for k, (x, y, w, h) in r.get("_boxes", {}).items():
                if k not in COLORS:
                    continue
                x0, y0 = x_off + x * dw - 4, m + y * dh - 4
                x1, y1 = x_off + (x + w) * dw + 4, m + (y + h) * dh + 4
                focused = k == self.focus_field
                tag = f"box_{k}"
                c.create_rectangle(x0, y0, x1, y1, outline=COLORS[k], width=4 if focused else 2, tags=tag)
                t = c.create_text(x0 + 3, y0 - 1, anchor="sw", text=LABELS[k], fill="white",
                                  font=(FONT, 9, "bold"), tags=tag)
                bb = c.bbox(t)
                c.tag_lower(c.create_rectangle(bb[0] - 3, bb[1], bb[2] + 3, bb[3], fill=COLORS[k],
                                               outline="", tags=tag), t)
                c.tag_bind(tag, "<Button-1>", lambda e, k=k: self.entries[k].focus_set())
                if k == scroll_to:
                    target_y = y0
        total_h = dh + 2 * m
        c.configure(scrollregion=(0, 0, max(cw, dw + 2 * m), total_h))
        if target_y is not None and total_h > ch:
            c.yview_moveto(max(0.0, (target_y - ch / 3) / total_h))

    # ================= Export =================
    def export(self):
        if self.busy:
            messagebox.showinfo("กำลัง OCR", "รอให้ OCR เสร็จ หรือกด \"หยุด OCR\" ก่อน Export")
            return
        if not self.commit_form():
            return
        rows = [(self.items[i]["page"], self.items[i]["r"]) for i in self.tree.get_children()
                if self.items[i]["r"] is not None]
        if not rows:
            messagebox.showinfo("ไม่มีข้อมูล", "ยังไม่มีหน้าที่ OCR เสร็จ")
            return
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
            core.write_excel(rows, path)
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
        if self.busy and not messagebox.askyesno("กำลัง OCR", "กำลัง OCR อยู่ ต้องการปิดโปรแกรมหรือไม่?"):
            return
        if not self.busy and not self._confirm_discard("ปิดโปรแกรม"):
            return
        self.cancel = True
        self.destroy()


if __name__ == "__main__":
    App().mainloop()
