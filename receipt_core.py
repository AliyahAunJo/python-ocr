"""แกนหลัก: PDF สแกน -> OCR (RapidOCR, ภาษาไทย) -> ดึงข้อมูลใบเสร็จ -> Excel
ไม่ขึ้นกับ GUI ใช้ผ่านบรรทัดคำสั่งได้:  python receipt_core.py ไฟล์.pdf [-o ผลลัพธ์.xlsx]
"""
import re
from pathlib import Path

DATE_RE = re.compile(r"(\d{1,2})\s*-\s*([ก-๙]+(?:\.[ก-๙]+)*)\.?\s*-\s*(\d{2,4})")
RCPT_RE = re.compile(r"([0-9A-Za-z]{2})\s*/\s*(\d{1,3})\s*/\s*(\d{3,7})")
AMOUNT_RE = re.compile(r"^\d{1,3}(?:,\d{3})*(?:\.\d{1,2})?$|^\d+(?:\.\d{1,2})?$")

FIELDS = [("delivery_date", "วันที่ใบส่งของ"),
          ("receipt_date", "วันที่ใบเสร็จรับเงิน"), ("doc_no", "เลขที่"),
          ("payer", "ได้รับเงินจาก"), ("amount", "จำนวนเงิน")]

_engine = None


def _models_dir():
    """โฟลเดอร์ models (โมเดล OCR ที่แถมมากับโปรแกรม ใช้ออฟไลน์ ไม่ต้องดาวน์โหลด)"""
    import sys
    base = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent))
    return base / "models"


def get_engine():
    """โหลดโมเดล OCR ครั้งเดียว"""
    global _engine
    if _engine is None:
        from rapidocr import LangRec, ModelType, OCRVersion, RapidOCR
        params = {"Rec.lang_type": LangRec.TH, "Rec.ocr_version": OCRVersion.PPOCRV5,
                  "Rec.model_type": ModelType.MOBILE, "Global.log_level": "error"}
        md = _models_dir()
        files = {"Det.model_path": "PP-OCRv6_det_small.onnx",
                 "Cls.model_path": "ch_ppocr_mobile_v2.0_cls_mobile.onnx",
                 "Rec.model_path": "th_PP-OCRv5_rec_mobile.onnx"}
        if all((md / f).exists() for f in files.values()):
            params.update({k: str(md / f) for k, f in files.items()})
        _engine = RapidOCR(params=params)
    return _engine


def ocr_image(img):
    """img: PIL image -> รายการ token {text,x,y,w,h} พิกัด 0-1 (y=0 บนสุด)"""
    import numpy as np
    W, H = img.size
    r = get_engine()(np.array(img.convert("RGB")))
    out = []
    if r.boxes is None:
        return out
    for box, txt in zip(r.boxes, r.txts):
        xs = [p[0] for p in box]; ys = [p[1] for p in box]
        out.append({"text": txt, "x": min(xs) / W, "y": min(ys) / H,
                    "w": (max(xs) - min(xs)) / W, "h": (max(ys) - min(ys)) / H})
    return out


def render_pages(pdf, dpi=200):
    """เรนเดอร์ทีละหน้าเป็นภาพ (pypdfium2 ไม่ต้องติดตั้งโปรแกรมเพิ่ม)"""
    import pypdfium2 as pdfium
    doc = pdfium.PdfDocument(str(pdf))
    try:
        n = len(doc)
        for i in range(n):
            yield i + 1, n, doc[i].render(scale=dpi / 72).to_pil()
    finally:
        doc.close()


def count_pages(pdf):
    import pypdfium2 as pdfium
    doc = pdfium.PdfDocument(str(pdf))
    try:
        return len(doc)
    finally:
        doc.close()


class PageRenderer:
    """เปิด PDF ค้างไว้เพื่อเรนเดอร์หน้าใดก็ได้ตามต้องการ (ใช้ในเธรดเดียว แล้วเรียก close())"""

    def __init__(self):
        self.docs = {}

    def render(self, path, page, dpi=200):
        import pypdfium2 as pdfium
        doc = self.docs.get(path)
        if doc is None:
            doc = self.docs[path] = pdfium.PdfDocument(str(path))
        return doc[page - 1].render(scale=dpi / 72).to_pil()

    def close(self):
        for d in self.docs.values():
            d.close()
        self.docs.clear()


def read_region(img, box, scale=1):
    """อ่านข้อความเฉพาะในกรอบที่ผู้ใช้กวาด: box = (x, y, w, h) พิกัด 0-1 ของทั้งหน้า (y=0 บนสุด)
    ตัดภาพเฉพาะกรอบ (+ขอบเล็กน้อย) ไป OCR แล้วทิ้งตัวอักษรเศษที่ล้ำออกนอกกรอบ"""
    import numpy as np
    from PIL import Image
    W, H = img.size
    x, y, w, h = box
    X0, Y0, X1, Y1 = x * W, y * H, (x + w) * W, (y + h) * H
    px, py = 3.0, 3.0   # ขอบเผื่อน้อยๆ กันข้อความข้างเคียงติดเข้ามา
    cx0, cy0 = max(0, int(X0 - px)), max(0, int(Y0 - py))
    cx1, cy1 = min(W, int(X1 + px)), min(H, int(Y1 + py))
    if cx1 - cx0 < 4 or cy1 - cy0 < 4:
        return ""
    m = 20  # ขอบขาวรอบภาพ ช่วยให้ตัวตรวจจับข้อความเจอตัวอักษรที่ชิดขอบ
    canvas = Image.new("RGB", (cx1 - cx0 + 2 * m, cy1 - cy0 + 2 * m), "white")
    canvas.paste(img.crop((cx0, cy0, cx1, cy1)).convert("RGB"), (m, m))
    if scale != 1:      # ขยายภาพก่อนอ่าน ช่วยตัวอักษรเล็ก/จางให้ชัดขึ้น (พิกัดทั้งหมดขยายตาม)
        canvas = canvas.resize((int(canvas.width * scale), int(canvas.height * scale)), Image.LANCZOS)
        m = m * scale
    arr = np.array(canvas)
    # พื้นที่ว่าง (แทบไม่มีหมึก) -> ไม่มีข้อความ ไม่ต้องให้โมเดลเดา
    region = np.array(img.crop((int(X0), int(Y0), max(int(X1), int(X0) + 1), max(int(Y1), int(Y0) + 1))).convert("L"))
    if region.size == 0 or (region < 140).mean() < 0.004:
        return ""
    r = get_engine()(arr)
    rx0, ry0, rx1, ry1 = [v * scale for v in (X0 - cx0, Y0 - cy0, X1 - cx0, Y1 - cy0)]
    rx0, ry0, rx1, ry1 = rx0 + m, ry0 + m, rx1 + m, ry1 + m
    tx, ty = 3.0 * scale, 3.0 * scale
    items = []  # (กลางแนวตั้ง, ซ้ายสุด, สูง, ข้อความ)
    boxes = getattr(r, "boxes", None)
    if boxes is not None:
        for b4, txt in zip(boxes, r.txts):
            xs = [p[0] for p in b4]; ys = [p[1] for p in b4]
            cxm, cym = (min(xs) + max(xs)) / 2, (min(ys) + max(ys)) / 2
            tw, th = max(max(xs) - min(xs), 1.0), max(max(ys) - min(ys), 1.0)
            ox = min(max(xs), rx1 + tx) - max(min(xs), rx0 - tx)     # ส่วนที่ซ้อนกับกรอบ
            oy = min(max(ys), ry1 + ty) - max(min(ys), ry0 - ty)
            # ต้องอยู่ในกรอบจริง: จุดกึ่งกลางในกรอบ และส่วนใหญ่ของข้อความ (>=50%) ซ้อนกับกรอบ
            if (rx0 - tx <= cxm <= rx1 + tx and ry0 - ty <= cym <= ry1 + ty and txt.strip()
                    and ox >= 0.5 * tw and oy >= 0.5 * th):
                items.append((cym, min(xs), max(ys) - min(ys), txt.strip()))
    if not items:  # ตรวจจับไม่เจอ (กรอบเล็กมาก) -> ให้โมเดลอ่านทั้งภาพเป็น 1 บรรทัด
        r2 = get_engine()(arr, use_det=False, use_cls=False, use_rec=True)
        return " ".join(t.strip() for t in (r2.txts or ()) if t.strip())
    items.sort()
    lines, cur = [], [items[0]]
    for it in items[1:]:
        avg_h = sum(i[2] for i in cur) / len(cur)
        if it[0] - sum(i[0] for i in cur) / len(cur) > 0.6 * avg_h:
            lines.append(cur); cur = [it]
        else:
            cur.append(it)
    lines.append(cur)
    return " ".join(t[3] for ln in lines for t in sorted(ln, key=lambda i: i[1]))


def estimate_shift(ref, img, width=700):
    """หาว่าหน้า img เลื่อน (สแกนขยับ) จากหน้าต้นแบบ ref เท่าไร ด้วย phase correlation
    คืน (dx, dy) หน่วย 0-1 ของขนาดหน้า : ตำแหน่งในหน้า img = ตำแหน่งในหน้าต้นแบบ + (dx, dy)
    เลื่อนเกิน 8% ถือว่าไม่น่าเชื่อถือ -> (0, 0)"""
    import numpy as np
    from PIL import Image

    def prep(im):
        g = im.convert("L")
        g = g.resize((width, max(1, int(g.height * width / g.width))), Image.BILINEAR)
        a = 255.0 - np.asarray(g, dtype=np.float32)
        return a - a.mean()
    try:
        a, b = prep(ref), prep(img)
        h, w = min(a.shape[0], b.shape[0]), min(a.shape[1], b.shape[1])
        a, b = a[:h, :w], b[:h, :w]
        win = np.outer(np.hanning(h), np.hanning(w)).astype(np.float32)
        fa, fb = np.fft.fft2(a * win), np.fft.fft2(b * win)
        cross = fb * np.conj(fa)
        cross /= np.abs(cross) + 1e-6
        corr = np.fft.ifft2(cross).real
        iy, ix = np.unravel_index(np.argmax(corr), corr.shape)
        dy = iy - h if iy > h // 2 else iy
        dx = ix - w if ix > w // 2 else ix
        if abs(dx) / w > 0.08 or abs(dy) / h > 0.08:
            return (0.0, 0.0)
        return (float(dx) / w, float(dy) / h)
    except Exception:  # noqa
        return (0.0, 0.0)


def shift_box(box, shift):
    x, y, w, h = box
    return [min(max(x + shift[0], 0.0), 1.0 - w), min(max(y + shift[1], 0.0), 1.0 - h), w, h]


def align_box(ref_img, img, box, shift=(0.0, 0.0)):
    """ปรับกรอบให้ตรงกับหน้า img อีกชั้น โดยเทียบภาพรอบๆ กรอบกับหน้าต้นแบบ (แก้สแกนเอียง/เลื่อนไม่เท่ากันทั้งหน้า)
    คืนกรอบ [x, y, w, h] ที่ใช้อ่านจริงบนหน้า img"""
    b0 = shift_box(box, shift)
    if ref_img is None:
        return b0
    mx, my = 0.03, 0.02
    try:
        x, y, w, h = box
        W, H = ref_img.size
        W2, H2 = img.size
        a = ref_img.crop((int((x - mx) * W), int((y - my) * H), int((x + w + mx) * W), int((y + h + my) * H)))
        bx, by = b0[0], b0[1]
        b = img.crop((int((bx - mx) * W2), int((by - my) * H2), int((bx + w + mx) * W2), int((by + h + my) * H2)))
        if min(a.size) < 16 or min(b.size) < 16:
            return b0
        d = estimate_shift(a, b, width=min(a.width, b.width))
        dx, dy = d[0] * a.width / W, d[1] * a.height / H
        if abs(dx) > 0.012 or abs(dy) > 0.012:
            return b0
        return shift_box(b0, (dx, dy))
    except Exception:  # noqa
        return b0


_TH_DIGITS = str.maketrans("๐๑๒๓๔๕๖๗๘๙OoIl|", "012345678900111")
_LOOSE_DATE = re.compile(r"^\s*([0-9๐-๙OoIl|]{1,2})\s*[-–—/.]\s*([ก-๙.]{1,6})\s*[-–—/.]\s*([0-9๐-๙OoIl|]{2,4})\s*$")


_DATE_IN = re.compile(r"([0-9๐-๙OoIl|]{1,2})\s*[-–—/.]\s*([ก-๙.]{1,6})\s*[-–—/.]\s*([0-9๐-๙OoIl|]{2,4})")

# ชนิดข้อมูลของแต่ละช่อง (ผู้ใช้เลือก) -> กรองเฉพาะตัวอักษรที่ควรมีในช่องนั้น
KINDS = [("auto", "อัตโนมัติ"), ("text", "ข้อความทั้งหมด"), ("letters", "ตัวอักษรเท่านั้น"),
         ("digits", "ตัวเลขเท่านั้น"), ("numsym", "ตัวเลข+อักขระพิเศษ"), ("amount", "จำนวนเงิน"),
         ("date", "วันที่")]
SYMBOLS = "/-.,:()#+%&*_="
# ตัวอักษรที่ OCR มักอ่านสลับกับตัวเลข (ใช้เฉพาะช่องที่เป็นตัวเลข)
_DIGIT_LIKE = {"O": "0", "o": "0", "D": "0", "Q": "0", "I": "1", "l": "1", "|": "1", "!": "1", "i": "1",
               "S": "5", "s": "5", "Z": "2", "z": "2", "B": "8", "G": "6", "b": "6", "g": "9", "q": "9",
               "๐": "0", "๑": "1", "๒": "2", "๓": "3", "๔": "4", "๕": "5", "๖": "6", "๗": "7", "๘": "8", "๙": "9"}


def _is_letter(ch):
    return ("\u0e01" <= ch <= "\u0e4e") or (ch.isascii() and ch.isalpha())


def filter_text(text, kind):
    """กรองค่าที่อ่านได้ตามชนิดของช่อง ทิ้งตัวอักษรที่ไม่ควรมี และแก้ตัวที่ OCR อ่านสลับ (O->0, l->1 ...)
    kind: text | letters | digits | numsym | amount | date | auto0 (ไม่กรอง แค่จัดวันที่ถ้าเป็นวันที่)"""
    t = re.sub(r"\s+", " ", str(text or "")).strip()
    if not t or kind == "text":
        return t
    if kind == "auto0":
        return normalize_date(t)
    if kind == "date":
        d = normalize_date(t, search=True)
        return d if d != t or _LOOSE_DATE.match(t) else t
    if kind == "letters":
        out = "".join(ch if _is_letter(ch) or ch == " " else " " for ch in t)
        words = out.split()
        thai = sum(1 for ch in out if "\u0e01" <= ch <= "\u0e4e")
        latin = sum(1 for ch in out if ch.isascii() and ch.isalpha())
        if thai >= 2 * latin:   # ข้อความไทยเป็นหลัก -> คำภาษาอังกฤษที่ปนมามักเป็นเศษจากเส้น/ตัวเลขที่อ่านเพี้ยน (V, VME, uengng)
            words = [w for w in words if not w.isascii()]
        elif thai > latin:
            words = [w for w in words if not (w.isascii() and len(w) <= 2)]
        return " ".join(words)
    if kind in ("digits", "numsym", "amount"):
        mapped = "".join(_DIGIT_LIKE.get(ch, ch) for ch in t)
        if kind == "digits":
            return "".join(ch for ch in mapped if ch.isdigit())
        if kind == "numsym":
            out = "".join(ch for ch in mapped if ch.isdigit() or ch in SYMBOLS)
            return out.strip(".,-:")
        # amount: เก็บเฉพาะเลข , . - แล้วจัดรูปแบบ 1,234.50
        out = "".join(ch for ch in mapped if ch.isdigit() or ch in ",.-")
        neg = out.startswith("-")
        out = out.replace("-", "")
        if re.fullmatch(r"\d{1,3}(\.\d{3})+", out):          # 5.700 = 5,700 (จุดที่อ่านแทนจุลภาค)
            out = out.replace(".", "")
        if "." not in out and re.search(r",\d{2}$", out):   # 5700,00 / 1,234,56 -> ทศนิยม
            head, _, dec = out.rpartition(",")
            out = head + "." + dec
        out = out.replace(",", "")
        if out.count(".") > 1:
            head, _, dec = out.rpartition(".")
            out = head.replace(".", "") + "." + dec
        if not re.fullmatch(r"\d+(\.\d+)?", out):
            return out
        v = float(out)
        res = f"{v:,.2f}" if "." in out else f"{int(v):,}"
        return ("-" if neg else "") + res
    return t


def infer_kind(ref_shape):
    """โหมดอัตโนมัติ: เดาชนิดของช่องจากรูปแบบค่าหน้าแรก"""
    if not ref_shape:
        return "auto0"
    if ref_shape in ("9-ก.ก.-9", "9-ก.-9"):
        return "date"
    if set(ref_shape) <= set("9" + SYMBOLS):
        return "numsym"
    if set(ref_shape) <= set("กA"):
        return "letters"
    return "auto0"


def normalize_date(text, search=False):
    """แก้วันที่รูปแบบ 16-ม.ค.-69 ที่ OCR อ่านเพี้ยน: เลขไทย/ตัวอักษรที่หน้าตาคล้ายเลข (O->0, l->1),
    ชื่อเดือนผิด/ตกหล่น (ม.ก.->ม.ค., ม.->ม.ค.), ตัวคั่นผิด คืนค่าเดิมถ้าไม่ใช่รูปแบบวันที่"""
    m = _LOOSE_DATE.match(str(text or ""))
    if not m and search:        # ตัดเฉพาะส่วนที่เป็นวันที่ ทิ้งข้อความอื่นที่ติดมา
        m = _DATE_IN.search(str(text or ""))
    if not m:
        return text
    d, mon, y = (m.group(1).translate(_TH_DIGITS), m.group(2).strip("."), m.group(3).translate(_TH_DIGITS))
    if not (d.isdigit() and y.isdigit() and 1 <= int(d) <= 31):
        return text
    mon = mon + "."
    cand = [x for x in MONTHS if x.startswith(mon)]
    if mon in MONTHS:
        mon_fixed = mon
    elif len(cand) == 1:
        mon_fixed = cand[0]
    else:
        mon_fixed = fix_month(mon.rstrip("."))
        if mon_fixed not in MONTHS:
            return text
    return f"{int(d)}-{mon_fixed}-{y}"


def shape(text):
    """รูปแบบของข้อความ ใช้เทียบหน้าแรกกับหน้าอื่น: เลข->9 ไทย->ก อังกฤษ->A ตัวเดียวกันติดกันยุบเป็นตัวเดียว
    ตัดช่องว่างและจุลภาคคั่นหลักพันทิ้ง (8,700 กับ 650 ถือว่ารูปแบบเดียวกัน)"""
    import re as _re
    t = _re.sub(r"(?<=\d),(?=\d{3})", "", str(text or ""))
    out = []
    for ch in t:
        if ch.isspace():
            continue
        c = "9" if ch.isdigit() else "ก" if "\u0e00" <= ch <= "\u0e7f" else "A" if ch.isalpha() else ch
        if not out or out[-1] != c:
            out.append(c)
    return "".join(out)


def _candidates(box):
    """ตำแหน่งสำรองที่ลองอ่านเมื่อรูปแบบไม่ตรงกับหน้าแรก (เลื่อนเล็กน้อย / หดกรอบ) เรียงจากใกล้ไปไกล"""
    x, y, w, h = box
    out = []
    for dx, dy in ((0, .006), (0, -.006), (.008, 0), (-.008, 0), (.008, .006), (-.008, -.006),
                   (.016, 0), (-.016, 0), (0, .012), (0, -.012)):
        out.append([min(max(x + dx, 0), 1 - w), min(max(y + dy, 0), 1 - h), w, h])
    sx, sy = w * 0.12, h * 0.12
    out.append([x + sx, y + sy, max(w - 2 * sx, 0.004), max(h - 2 * sy, 0.004)])
    return out


def read_regions_checked(img, fields, ref, shift=(0.0, 0.0), ref_img=None, kinds=None):
    """อ่านทุกช่อง แล้วเทียบรูปแบบกับค่าของหน้าแรก (ref = {id: shape})
    ถ้าไม่ตรง (เช่นมีข้อความอื่นติดมา/พื้นที่เลื่อน) จะลองเลื่อน/หดกรอบอัตโนมัติ
    ref_img = ภาพหน้าแรก (ถ้ามี) ใช้จัดกรอบให้ตรงกับหน้านี้ ; shift = ที่หน้านี้เลื่อนจากหน้าแรก
    คืน ({id: ค่า}, {id ที่ปรับตำแหน่งอัตโนมัติ}, {id: กรอบที่ใช้อ่านจริงบนหน้านี้})"""
    vals, adjusted, used = {}, set(), {}
    kinds = kinds or {}
    for fid, box in fields:
        try:
            k = kinds.get(fid, "auto")
            k = infer_kind(ref.get(fid)) if k == "auto" else k

            def clean(v, k=k):
                return filter_text(v, k)
            box = align_box(ref_img, img, box, shift)   # ชดเชยที่หน้านี้สแกนเลื่อน/เอียงจากหน้าแรก
            used[fid] = box
            v = clean(read_region(img, box))
            want = ref.get(fid)
            if want and shape(v) != want:
                v2 = clean(read_region(img, box, 2))       # ลองอ่านภาพขยาย 2 เท่า
                if v2 and shape(v2) == want:
                    v, _ = v2, None
            if want and shape(v) != want:
                for cand in _candidates(box):
                    v2 = clean(read_region(img, cand))
                    if v2 and shape(v2) == want:
                        v, _ = v2, adjusted.add(fid)
                        used[fid] = cand
                        break
            vals[fid] = v
        except Exception:  # noqa
            vals[fid] = ""
    return vals, adjusted, used


def read_regions(img, fields):
    """fields: รายการ (id, box) -> {id: ข้อความที่อ่านได้}"""
    out = {}
    for fid, box in fields:
        try:
            out[fid] = read_region(img, box)
        except Exception:  # noqa  อ่านช่องใดช่องหนึ่งพลาดไม่ให้ล้มทั้งหน้า
            out[fid] = ""
    return out


MONTHS = ["ม.ค.", "ก.พ.", "มี.ค.", "เม.ย.", "พ.ค.", "มิ.ย.", "ก.ค.", "ส.ค.", "ก.ย.", "ต.ค.", "พ.ย.", "ธ.ค."]


def _dist(a, b):
    d = list(range(len(b) + 1))
    for i, ca in enumerate(a, 1):
        prev, d[0] = d[0], i
        for j, cb in enumerate(b, 1):
            prev, d[j] = d[j], min(d[j] + 1, d[j - 1] + 1, prev + (ca != cb))
    return d[-1]


def fix_month(m):
    """แก้ชื่อเดือนที่ OCR อ่านเพี้ยน (เช่น ม.ก. -> ม.ค.) ให้เป็นชื่อเดือนย่อที่ใกล้ที่สุด"""
    m = m.rstrip(".") + "."
    best = min(MONTHS, key=lambda x: _dist(m, x))
    return best if _dist(m, best) <= 1 else m


def clean_name(s):
    s = re.sub(r"^[\s:.\-]+|[\s:.\-ๆ|]+$", "", s)
    return re.sub(r"\s+", " ", s)


def _bx(*toks):
    """กรอบ (x, y, w, h) พิกัด 0-1 ที่ครอบ token ทั้งหมด ใช้วาดบนภาพตัวอย่างใน GUI"""
    x0 = min(t["x"] for t in toks); y0 = min(t["y"] for t in toks)
    x1 = max(t["x"] + t["w"] for t in toks); y1 = max(t["y"] + t["h"] for t in toks)
    return (float(x0), float(y0), float(x1 - x0), float(y1 - y0))


def parse_page(tokens):
    """คืน dict ของแต่ละช่อง + "_boxes" = ตำแหน่งบนหน้า (ใช้แสดงผล ไม่ถูกเขียนลง Excel)"""
    toks = sorted(tokens, key=lambda t: (t["y"], t["x"]))
    res = {"delivery_date": "", "receipt_date": "", "doc_no": "", "payer": "", "amount": None}
    boxes = {}
    res["_boxes"] = boxes

    # เลขที่ (เลขฝั่งซ้ายของใบเสร็จ เช่น 69/1/00325) แก้ตัวอักษรที่ OCR อ่านเพี้ยน G->6, O->0
    for t in toks:
        if t["x"] < 0.4 and t["y"] < 0.25:
            m = RCPT_RE.search(t["text"])
            if m:
                yy = m.group(1).translate(str.maketrans("GgOoIl", "690011"))
                res["doc_no"] = f"{yy}/{m.group(2)}/{m.group(3)}"
                boxes["doc_no"] = _bx(t)
                break

    # วันที่: ใบส่งของอยู่บน, ใบเสร็จรับเงินอยู่ล่าง (ฝั่งขวา)
    dates = []
    for t in toks:
        if t["x"] > 0.5 and t["y"] < 0.4:
            m = DATE_RE.search(t["text"])
            if m:
                dates.append((f"{int(m.group(1))}-{fix_month(m.group(2))}-{m.group(3)}", t))
    if dates:
        res["delivery_date"] = dates[0][0]
        boxes["delivery_date"] = _bx(dates[0][1])
    if len(dates) > 1:
        res["receipt_date"] = dates[1][0]
        boxes["receipt_date"] = _bx(dates[1][1])

    # ได้รับเงินจาก
    for t in toks:
        if "ได้รับเงินจาก" in t["text"]:
            name = t["text"].split("ได้รับเงินจาก", 1)[1]
            used = [t]
            if not clean_name(name):
                same = [u for u in toks if u is not t and abs(u["y"] - t["y"]) < 0.015 and u["x"] > t["x"] + t["w"] - 0.02]
                name = " ".join(u["text"] for u in sorted(same, key=lambda u: u["x"]))
                used = same or used
            res["payer"] = clean_name(name)
            if res["payer"]:
                boxes["payer"] = _bx(*used)
            break

    # จำนวนเงิน: ตัวเลขในแถวเดียวกับ "จำนวนเงิน" ก่อนคำว่า บาท
    label = next((t for t in toks if "จำนวนเงิน" in t["text"]), None)
    ly = label["y"] if label else 0.26
    row = [t for t in toks if abs(t["y"] - ly) < 0.025 and t["x"] < 0.5]
    for t in sorted(row, key=lambda t: t["x"]):
        txt = t["text"].replace(" ", "")
        if AMOUNT_RE.match(txt):
            res["amount"] = float(txt.replace(",", ""))
            boxes["amount"] = _bx(t)
            break
    return res


def write_excel(rows, path, extra=()):
    """rows: รายการ (หน้า, ผลลัพธ์) ; ผลลัพธ์แต่ละแถวมีคีย์ "file" = ชื่อไฟล์ PDF ต้นทาง
    extra: ช่องที่ผู้ใช้กำหนดเอง [(id, หัวข้อ), ...] ค่าอยู่ใน r["custom"][id] ต่อท้ายช่องมาตรฐาน"""
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    wb = Workbook()
    ws = wb.active
    ws.title = "ใบเสร็จรับเงิน"
    ws.append(["ชื่อไฟล์", "หน้า"] + [h for _, h in FIELDS] + [t for _, t in extra] + ["หมายเหตุ"])
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="1F4E78")
        c.alignment = Alignment(horizontal="center", vertical="center")
    warn = PatternFill("solid", fgColor="FFF2CC")
    amount_col = 2 + [k for k, _ in FIELDS].index("amount") + 1
    for page, r in rows:
        missing = [h for k, h in FIELDS if r[k] in ("", None)]
        notes = [("ไม่พบ: " + ", ".join(missing))] if missing else []
        if r.get("_edited"):
            notes.append("แก้ไขด้วยมือ")
        custom = r.get("custom") or {}
        ws.append([r.get("file", ""), page] + [r[k] for k, _ in FIELDS]
                  + [custom.get(fid, "") for fid, _ in extra] + [" / ".join(notes)])
        rr = ws.max_row
        for j, (k, _) in enumerate(FIELDS, start=3):
            if r[k] in ("", None):
                ws.cell(rr, j).fill = warn
        ws.cell(rr, amount_col).number_format = "#,##0.00"
        ws.cell(rr, 2).alignment = Alignment(horizontal="center")
    widths = [30, 8, 18, 22, 16, 28, 14] + [24] * len(extra) + [26]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A2"
    wb.save(path)


def write_excel_custom(rows, path, fields, ref=None):
    """V6: Excel จากช่องที่ผู้ใช้กวาดเองทั้งหมด (ใช้กับ PDF แบบใดก็ได้)
    rows: [(หน้า, ผลลัพธ์)] โดย r["file"] = ชื่อไฟล์, r["custom"][id] = ค่า ; fields: [(id, หัวข้อ), ...]"""
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    wb = Workbook()
    ws = wb.active
    ws.title = "ข้อมูลจาก PDF"
    ws.append(["ชื่อไฟล์", "หน้า"] + [t for _, t in fields] + ["หมายเหตุ"])
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="1F4E78")
        c.alignment = Alignment(horizontal="center", vertical="center")
    warn = PatternFill("solid", fgColor="FFF2CC")
    bad_fill = PatternFill("solid", fgColor="F8CBAD")
    for page, r in rows:
        custom = r.get("custom") or {}
        vals = [custom.get(fid, "") for fid, _ in fields]
        missing = [t for (fid, t), v in zip(fields, vals) if not str(v).strip()]
        notes = ["ว่าง: " + ", ".join(missing)] if missing else []
        bad = [t for fid, t in fields if fid in (r.get("_flags") or ())]
        if bad:
            notes.append("รูปแบบไม่ตรงหน้าแรก: " + ", ".join(bad))
        adj = [t for fid, t in fields if fid in (r.get("_adjusted") or ())]
        if adj:
            notes.append("ปรับตำแหน่งอัตโนมัติ: " + ", ".join(adj))
        if r.get("_edited"):
            notes.append("แก้ไขด้วยมือ")
        ws.append([r.get("file", ""), page] + vals + [" / ".join(notes)])
        rr = ws.max_row
        ws.cell(rr, 2).alignment = Alignment(horizontal="center")
        for j, ((fid, _t), v) in enumerate(zip(fields, vals), start=3):
            if not str(v).strip():
                ws.cell(rr, j).fill = warn
            elif fid in (r.get("_flags") or ()):
                ws.cell(rr, j).fill = bad_fill
    for i, w in enumerate([30, 8] + [24] * len(fields) + [26], start=1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A2"
    wb.save(path)


def read_pdf(pdf, progress=None):
    """อ่าน PDF ทั้งไฟล์ (ยังไม่เขียน Excel) คืนรายการ (หน้า, ผลลัพธ์) ; progress(หน้า, จำนวนหน้า, ผลของหน้านั้น)"""
    pdf = Path(pdf)
    rows = []
    for page, total, img in render_pages(pdf):
        r = parse_page(ocr_image(img))
        r["file"] = pdf.name
        rows.append((page, r))
        if progress:
            progress(page, total, r)
    return rows


def process_pdf(pdf, out=None, progress=None):
    """ประมวลผล PDF ทั้งไฟล์ คืน (path ของ Excel, rows)"""
    pdf = Path(pdf)
    out = Path(out) if out else pdf.with_suffix(".xlsx")
    rows = read_pdf(pdf, progress)
    write_excel(rows, out)
    return out, rows


if __name__ == "__main__":
    import argparse
    ap = argparse.ArgumentParser()
    ap.add_argument("pdf"); ap.add_argument("-o", "--output")
    a = ap.parse_args()
    path, _ = process_pdf(a.pdf, a.output, lambda p, n, r: print(f"หน้า {p}/{n}: {r}"))
    print("สร้างไฟล์แล้ว:", path)
