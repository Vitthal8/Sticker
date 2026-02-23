#!/usr/bin/env python3
"""
╔══════════════════════════════════════════════════════════════════╗
║           Sticker Layout Designer  v2.0                         ║
║   • All 25 NJ MPL presets   • Mail Merge (Excel/CSV)            ║
║   • Barcode & QR Code        • Live Canvas Preview              ║
╚══════════════════════════════════════════════════════════════════╝
"""

import csv, io, json, os, math, tkinter as tk
from copy import deepcopy
from tkinter import filedialog, messagebox
from typing import Optional

import customtkinter as ctk
from PIL import Image, ImageDraw, ImageFont, ImageTk

# ── Optional libraries (graceful fallback) ──────────────────────────
try:
    from reportlab.lib.pagesizes import A4 as RL_A4
    from reportlab.pdfgen import canvas as rl_canvas
    from reportlab.lib.units import cm as rl_cm
    from reportlab.lib.utils import ImageReader
    REPORTLAB_AVAILABLE = True
except ImportError:
    REPORTLAB_AVAILABLE = False

try:
    import openpyxl
    OPENPYXL_AVAILABLE = True
except ImportError:
    OPENPYXL_AVAILABLE = False

try:
    import barcode as barcode_lib
    from barcode.writer import ImageWriter as BarcodeImageWriter
    BARCODE_AVAILABLE = True
except ImportError:
    BARCODE_AVAILABLE = False

try:
    import qrcode as qrcode_lib
    QRCODE_AVAILABLE = True
except ImportError:
    QRCODE_AVAILABLE = False

# ───────────────────────────────────────────────────────────────────
#  CONSTANTS
# ───────────────────────────────────────────────────────────────────
APP_TITLE   = "Sticker Layout Designer"
APP_VERSION = "2.0.0"
A4_W_CM     = 21.0
A4_H_CM     = 29.7
BASE_DPI    = 96
CM_TO_PX    = BASE_DPI / 2.54     # ~37.8 px/cm
MOVE_STEP   = 0.05                 # cm per arrow-button press

# ── Colour palette ──────────────────────────────────────────────────
C = dict(
    bg        = "#0f1117",
    panel     = "#1a1d27",
    panel2    = "#22263a",
    border    = "#2e3452",
    accent    = "#6366f1",
    accent2   = "#4f46e5",
    green     = "#10b981",
    amber     = "#f59e0b",
    red       = "#ef4444",
    sky       = "#0ea5e9",
    text      = "#e2e8f0",
    muted     = "#64748b",
    paper     = "#ffffff",
    lbl_fill  = "#eff6ff",
    lbl_sel   = "#dbeafe",
    lbl_bord  = "#3b82f6",
    lbl_bord_s= "#ef4444",
    grid_line = "#d1d5db",
    shadow    = "#07090f",
)

# ───────────────────────────────────────────────────────────────────
#  PRESET CATALOGUE  – all 25 NJ MPL label types
# ───────────────────────────────────────────────────────────────────
PRESET_CATALOGUE = [
    {"product_code":"7128006","label":"01P","label_name":"NJ MPL 01P - 210 x 288 WS",  "top_margin":0.45,"side_margin":0.00,"label_width":21.00,"label_height":28.80,"h_gap":0.00,"v_gap":0.00},
    {"product_code":"7128017","label":"01P","label_name":"NJ MPL 01P - 210 x 297 WOD", "top_margin":0.00,"side_margin":0.00,"label_width":21.00,"label_height":29.70,"h_gap":0.00,"v_gap":0.00},
    {"product_code":"7128007","label":"02L","label_name":"NJ MPL 02L - 200 x 146 WR",  "top_margin":0.25,"side_margin":0.50,"label_width":20.00,"label_height":14.60,"h_gap":0.00,"v_gap":0.00},
    {"product_code":"7128010","label":"04P","label_name":"NJ MPL 04P - 100 x 145 WR",  "top_margin":0.35,"side_margin":0.30,"label_width":10.00,"label_height":14.50,"h_gap":0.30,"v_gap":0.00},
    {"product_code":"7128036","label":"06L","label_name":"NJ MPL 06L - 99 x 93 WR",    "top_margin":0.40,"side_margin":0.40,"label_width":9.90, "label_height":9.30, "h_gap":0.40,"v_gap":0.40},
    {"product_code":"7128012","label":"08L","label_name":"NJ MPL 08L - 100 x 72 WR",   "top_margin":0.45,"side_margin":0.35,"label_width":10.00,"label_height":7.20, "h_gap":0.30,"v_gap":0.00},
    {"product_code":"7128044","label":"08LA","label_name":"NJ MPL 08LA - 90 x 55 WR",  "top_margin":1.60,"side_margin":0.70,"label_width":9.00, "label_height":5.50, "h_gap":1.60,"v_gap":1.50},
    {"product_code":"7128065","label":"10L","label_name":"NJ MPL 10L - 105 x 57 WS",   "top_margin":0.60,"side_margin":0.00,"label_width":10.50,"label_height":5.70, "h_gap":0.00,"v_gap":0.00},
    {"product_code":"7128005","label":"12L","label_name":"NJ MPL 12L - 100 x 44 WR",   "top_margin":0.90,"side_margin":0.40,"label_width":10.00,"label_height":4.40, "h_gap":0.20,"v_gap":0.30},
    {"product_code":"7128035","label":"15L","label_name":"NJ MPL 15L - 61 x 21 WR",    "top_margin":3.60,"side_margin":1.05,"label_width":6.10, "label_height":2.10, "h_gap":0.30,"v_gap":3.00},
    {"product_code":"7128003","label":"16L","label_name":"NJ MPL 16L - 99 x 34 WR",    "top_margin":1.25,"side_margin":0.45,"label_width":9.90, "label_height":3.40, "h_gap":0.30,"v_gap":0.00},
    {"product_code":"7128039","label":"18L","label_name":"NJ MPL 18L - 63.5 x 46.6 WR","top_margin":0.87,"side_margin":0.68,"label_width":6.35, "label_height":4.66, "h_gap":0.30,"v_gap":0.00},
    {"product_code":"7128013","label":"21L","label_name":"NJ MPL 21L - 63.5 x 38 WR",  "top_margin":1.55,"side_margin":0.70,"label_width":6.35, "label_height":3.80, "h_gap":0.25,"v_gap":0.00},
    {"product_code":"7128063","label":"22L","label_name":"NJ MPL 22L - 100 x 24 WR",   "top_margin":0.15,"side_margin":0.35,"label_width":10.00,"label_height":2.40, "h_gap":0.30,"v_gap":0.30},
    {"product_code":"7128001","label":"24L","label_name":"NJ MPL 24L - 64 x 34 WR",    "top_margin":1.25,"side_margin":0.60,"label_width":6.40, "label_height":3.40, "h_gap":0.30,"v_gap":0.00},
    {"product_code":"7128030","label":"30L","label_name":"NJ MPL 30L - 67 x 27.5 WR",  "top_margin":0.40,"side_margin":0.40,"label_width":6.70, "label_height":2.75, "h_gap":0.10,"v_gap":0.15},
    {"product_code":"7128022","label":"30P","label_name":"NJ MPL 30P - 39 x 47.5 WR",  "top_margin":0.25,"side_margin":0.45,"label_width":3.90, "label_height":4.75, "h_gap":0.15,"v_gap":0.15},
    {"product_code":"7128037","label":"32P","label_name":"NJ MPL 32P - 25 x 70 WR",    "top_margin":0.55,"side_margin":0.50,"label_width":2.50, "label_height":7.00, "h_gap":0.00,"v_gap":0.20},
    {"product_code":"7128023","label":"40L","label_name":"NJ MPL 40L - 39 x 35 WR",    "top_margin":0.30,"side_margin":0.45,"label_width":3.90, "label_height":3.50, "h_gap":0.15,"v_gap":0.15},
    {"product_code":"7128029","label":"40P","label_name":"NJ MPL 40P - 18 x 73 WR",    "top_margin":0.25,"side_margin":0.60,"label_width":1.80, "label_height":7.30, "h_gap":0.20,"v_gap":0.00},
    {"product_code":"7128031","label":"48L","label_name":"NJ MPL 48L - 48 x 24 WR",    "top_margin":0.50,"side_margin":0.45,"label_width":4.80, "label_height":2.40, "h_gap":0.30,"v_gap":0.00},
    {"product_code":"7128038","label":"56L","label_name":"NJ MPL 56L - 48 x 20 WR",    "top_margin":0.20,"side_margin":0.60,"label_width":4.80, "label_height":2.00, "h_gap":0.20,"v_gap":0.10},
    {"product_code":"7128014","label":"65L","label_name":"NJ MPL 65L - 38 x 21 WR",    "top_margin":1.20,"side_margin":0.50,"label_width":3.80, "label_height":2.10, "h_gap":0.20,"v_gap":0.00},
    {"product_code":"7128015","label":"84L","label_name":"NJ MPL 84L - 46 x 11 WR",    "top_margin":1.80,"side_margin":0.55,"label_width":4.60, "label_height":1.10, "h_gap":0.50,"v_gap":0.15},
    {"product_code":"7128041","label":"110L","label_name":"NJ MPL 110L - 35 x 10 WR",  "top_margin":0.70,"side_margin":1.15,"label_width":3.50, "label_height":1.00, "h_gap":0.30,"v_gap":0.30},
]

PRESET_NAMES = [f"{p['label']:5s}  {p['label_name'].split(' - ')[1] if ' - ' in p['label_name'] else p['label_name']}"
                for p in PRESET_CATALOGUE]

BARCODE_TYPES = ["code128", "ean13", "ean8", "code39", "upca"]


# ───────────────────────────────────────────────────────────────────
#  DATA MODELS
# ───────────────────────────────────────────────────────────────────
class LabelConfig:
    """Sheet-layout parameters (margins, gaps, size, offset)."""

    DEFAULTS = dict(
        product_code="7128030", label="30L",
        label_name="NJ MPL 30L - 67 x 27.5 WR",
        top_margin=0.40, side_margin=0.40,
        label_width=6.70, label_height=2.75,
        h_gap=0.10, v_gap=0.15,
        offset_x=0.0, offset_y=0.0,
    )

    def __init__(self, **kw):
        for k, v in {**self.DEFAULTS, **kw}.items():
            setattr(self, k, v)

    def to_dict(self)  -> dict: return {k: getattr(self, k) for k in self.DEFAULTS}
    def copy(self)     -> "LabelConfig": return LabelConfig(**self.to_dict())
    def reset_offsets(self): self.offset_x = self.offset_y = 0.0

    @classmethod
    def from_dict(cls, d: dict) -> "LabelConfig":
        return cls(**{k: d.get(k, v) for k, v in cls.DEFAULTS.items()})

    def apply_preset(self, p: dict):
        for k in ("product_code","label","label_name","top_margin","side_margin",
                  "label_width","label_height","h_gap","v_gap"):
            if k in p:
                setattr(self, k, p[k])


# ── Label Template: what text / barcode / QR goes inside each label ─
class LabelTemplate:
    """Content design for a single label cell."""

    DEFAULTS = dict(
        line1_source="__static__", line1_static="",   line1_fontsize=8,
        line2_source="__static__", line2_static="",   line2_fontsize=7,
        line3_source="__static__", line3_static="",   line3_fontsize=6,
        barcode_enabled=False, barcode_source="__static__",
        barcode_static="",     barcode_type="code128",
        qr_enabled=False,      qr_source="__static__",
        qr_static="",          qr_position="right",
    )

    def __init__(self, **kw):
        for k, v in {**self.DEFAULTS, **kw}.items():
            setattr(self, k, v)

    def to_dict(self)  -> dict: return {k: getattr(self, k) for k in self.DEFAULTS}

    @classmethod
    def from_dict(cls, d: dict) -> "LabelTemplate":
        return cls(**{k: d.get(k, v) for k, v in cls.DEFAULTS.items()})


# ── Mail Merge data container ───────────────────────────────────────
class MailMergeData:
    """Holds records loaded from Excel or CSV."""

    def __init__(self):
        self.headers: list[str] = []
        self.records: list[dict] = []
        self.current_idx: int   = 0
        self.source_path: str   = ""

    # ── loaders ──────────────────────────────────────────────────
    def load_excel(self, path: str):
        if not OPENPYXL_AVAILABLE:
            raise RuntimeError("openpyxl not installed. Run: pip install openpyxl")
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        ws = wb.active
        rows = list(ws.iter_rows(values_only=True))
        wb.close()
        if not rows:
            raise ValueError("Excel file is empty.")
        self.headers = [str(c) if c is not None else f"Col{i}" for i, c in enumerate(rows[0])]
        self.records = [
            {self.headers[i]: (str(v) if v is not None else "")
             for i, v in enumerate(row) if i < len(self.headers)}
            for row in rows[1:] if any(v is not None for v in row)
        ]
        self.current_idx = 0
        self.source_path = path

    def load_csv(self, path: str):
        with open(path, newline="", encoding="utf-8-sig") as f:
            reader = csv.DictReader(f)
            self.headers = list(reader.fieldnames or [])
            self.records = [dict(row) for row in reader]
        self.current_idx = 0
        self.source_path = path

    # ── accessors ────────────────────────────────────────────────
    def get_record(self, idx: int) -> dict:
        if not self.records:
            return {}
        return self.records[idx % len(self.records)]

    @property
    def count(self) -> int:
        return len(self.records)

    def has_data(self) -> bool:
        return bool(self.records)

    def column_options(self) -> list[str]:
        return ["__static__"] + self.headers

    def resolve(self, source: str, static: str, record: dict) -> str:
        return static if source == "__static__" else record.get(source, static)


# ───────────────────────────────────────────────────────────────────
#  LAYOUT ENGINE
# ───────────────────────────────────────────────────────────────────
class LayoutEngine:
    """Calculate label positions on A4 sheet."""

    def __init__(self, cfg: LabelConfig, pw=A4_W_CM, ph=A4_H_CM):
        self.cfg = cfg
        self.pw  = pw
        self.ph  = ph

    def positions_cm(self) -> list[list[tuple[float, float]]]:
        cfg = self.cfg
        rows, y = [], cfg.top_margin + cfg.offset_y
        while y + cfg.label_height <= self.ph + 1e-6:
            row, x = [], cfg.side_margin + cfg.offset_x
            while x + cfg.label_width <= self.pw + 1e-6:
                row.append((round(x, 6), round(y, 6)))
                x += cfg.label_width + cfg.h_gap
            if row:
                rows.append(row)
            y += cfg.label_height + cfg.v_gap
        return rows

    def stats(self) -> dict:
        p = self.positions_cm()
        r, c = len(p), (len(p[0]) if p else 0)
        return {"rows": r, "cols": c, "total": r * c}


# ───────────────────────────────────────────────────────────────────
#  LABEL RENDERER  – draws one label as a PIL Image
# ───────────────────────────────────────────────────────────────────
class LabelRenderer:
    """
    Renders a single label cell into a PIL Image at any resolution.
    Called by PreviewPanel (canvas) and ExportEngine (PDF / PNG).
    """

    # Simple in-memory cache for generated barcode / QR images
    _barcode_cache: dict = {}
    _qr_cache: dict      = {}

    def __init__(self, cfg: LabelConfig, tmpl: LabelTemplate, merge: MailMergeData):
        self.cfg   = cfg
        self.tmpl  = tmpl
        self.merge = merge

    # ── public entry point ────────────────────────────────────────
    def render(self, width_px: int, height_px: int,
               record: Optional[dict] = None,
               selected: bool = False) -> Image.Image:
        """Return a PIL RGBA image of one label."""
        if record is None:
            record = {}

        t    = self.tmpl
        bg   = (219, 234, 254) if selected else (239, 246, 255)
        img  = Image.new("RGB", (width_px, height_px), bg)
        draw = ImageDraw.Draw(img)

        # ── resolve text lines ──────────────────────────────────
        lines = []
        for n in (1, 2, 3):
            src  = getattr(t, f"line{n}_source")
            stat = getattr(t, f"line{n}_static")
            fsz  = getattr(t, f"line{n}_fontsize")
            val  = self.merge.resolve(src, stat, record)
            if val.strip():
                lines.append((val, fsz))

        # ── geometry of zones ───────────────────────────────────
        PAD   = max(2, int(width_px * 0.02))
        tx0, ty0 = PAD, PAD
        tx1, ty1 = width_px - PAD, height_px - PAD

        # QR zone (right column)
        qr_img_pil = None
        if t.qr_enabled:
            qr_val = self.merge.resolve(t.qr_source, t.qr_static, record)
            if qr_val:
                qr_sz   = max(8, min(height_px - PAD*2, int(width_px * 0.28)))
                qr_img_pil = self._qr_image(qr_val, qr_sz)
                qx = width_px - qr_sz - PAD
                qy = (height_px - qr_sz) // 2
                img.paste(qr_img_pil, (qx, qy))
                tx1 = qx - PAD

        # Barcode zone (bottom strip)
        bc_img_pil = None
        if t.barcode_enabled:
            bc_val = self.merge.resolve(t.barcode_source, t.barcode_static, record)
            if bc_val:
                bc_h    = max(4, int(height_px * 0.36))
                bc_w    = tx1 - tx0
                bc_img_pil = self._barcode_image(bc_val, t.barcode_type, bc_w, bc_h)
                if bc_img_pil:
                    img.paste(bc_img_pil, (tx0, height_px - bc_h - PAD))
                    ty1 = height_px - bc_h - PAD * 2

        # ── text lines ──────────────────────────────────────────
        text_h = ty1 - ty0
        if lines and text_h > 4:
            step = text_h / len(lines)
            cx   = (tx0 + tx1) / 2
            for i, (txt, fsz) in enumerate(lines):
                fy = ty0 + step * i + step / 2
                font = self._font(fsz)
                draw.text((cx, fy), txt, font=font, fill=(15, 40, 90), anchor="mm")

        # ── border ──────────────────────────────────────────────
        bord = (239, 68, 68) if selected else (59, 130, 246)
        bw   = 3 if selected else 1
        draw.rectangle([0, 0, width_px-1, height_px-1], outline=bord, width=bw)

        return img

    # ── helpers ───────────────────────────────────────────────────
    @staticmethod
    def _font(size: int) -> ImageFont.FreeTypeFont:
        for name in ("arialbd.ttf", "Arial Bold.ttf", "DejaVuSans-Bold.ttf",
                     "arial.ttf", "Arial.ttf", "DejaVuSans.ttf"):
            try:
                return ImageFont.truetype(name, size=max(6, size))
            except IOError:
                pass
        return ImageFont.load_default()

    @classmethod
    def _qr_image(cls, value: str, size: int) -> Image.Image:
        key = (value, size)
        if key not in cls._qr_cache:
            if QRCODE_AVAILABLE:
                try:
                    qr = qrcode_lib.QRCode(
                        box_size=max(1, size // 21), border=1,
                        error_correction=qrcode_lib.constants.ERROR_CORRECT_M)
                    qr.add_data(value)
                    qr.make(fit=True)
                    img = qr.make_image(fill_color="black", back_color="white").convert("RGB")
                    cls._qr_cache[key] = img.resize((size, size), Image.LANCZOS)
                except Exception:
                    cls._qr_cache[key] = cls._placeholder(size, size, "QR")
            else:
                cls._qr_cache[key] = cls._placeholder(size, size, "QR")
        return cls._qr_cache[key]

    @classmethod
    def _barcode_image(cls, value: str, bc_type: str,
                       w: int, h: int) -> Optional[Image.Image]:
        if w < 4 or h < 4:
            return None
        key = (value, bc_type, w, h)
        if key not in cls._barcode_cache:
            if BARCODE_AVAILABLE:
                try:
                    bc_class = barcode_lib.get_barcode_class(bc_type)
                    buf = io.BytesIO()
                    opts = {"write_text": False, "quiet_zone": 1,
                            "module_height": max(3.0, h / 3.0)}
                    bc_class(str(value), writer=BarcodeImageWriter()).write(buf, options=opts)
                    buf.seek(0)
                    img = Image.open(buf).convert("RGB")
                    cls._barcode_cache[key] = img.resize((w, h), Image.LANCZOS)
                except Exception:
                    cls._barcode_cache[key] = cls._placeholder(w, h, "BARCODE")
            else:
                cls._barcode_cache[key] = cls._placeholder(w, h, "BARCODE")
        return cls._barcode_cache[key]

    @staticmethod
    def _placeholder(w: int, h: int, label: str) -> Image.Image:
        img  = Image.new("RGB", (max(1,w), max(1,h)), (220, 220, 220))
        draw = ImageDraw.Draw(img)
        draw.rectangle([0,0,w-1,h-1], outline=(150,150,150), width=1)
        try:
            fnt = ImageFont.load_default()
            draw.text((w//2, h//2), label, font=fnt, fill=(100,100,100), anchor="mm")
        except Exception:
            pass
        return img

    # ── full-sheet PIL image (for PNG export) ────────────────────
    def render_sheet(self, records: list[dict], dpi: int = 300) -> Image.Image:
        scale  = dpi / 2.54
        iw, ih = int(A4_W_CM * scale), int(A4_H_CM * scale)
        sheet  = Image.new("RGB", (iw, ih), (255, 255, 255))

        engine    = LayoutEngine(self.cfg)
        positions = engine.positions_cm()
        lw_px = int(self.cfg.label_width  * scale)
        lh_px = int(self.cfg.label_height * scale)

        rec_idx = 0
        for row in positions:
            for (xc, yc) in row:
                rec = records[rec_idx % len(records)] if records else {}
                lbl = self.render(lw_px, lh_px, record=rec)
                sheet.paste(lbl, (int(xc * scale), int(yc * scale)))
                rec_idx += 1

        return sheet


# ───────────────────────────────────────────────────────────────────
#  PREVIEW PANEL
# ───────────────────────────────────────────────────────────────────
class PreviewPanel(ctk.CTkFrame):
    """Right panel: canvas preview of the A4 label sheet."""

    PAD = 20   # pixels around sheet

    def __init__(self, parent, cfg: LabelConfig, tmpl: LabelTemplate,
                 merge: MailMergeData, **kw):
        super().__init__(parent, fg_color=C["bg"], **kw)
        self.cfg         = cfg
        self.tmpl        = tmpl
        self.merge       = merge
        self.zoom        = 1.0
        self.show_grid   = True
        self.snap_grid   = False
        self.selected    = None       # (row, col)
        self._drag_org   = None
        self._cfg_bak    = None
        self._img_refs   = []         # keep PhotoImage alive
        self._renderer   = LabelRenderer(cfg, tmpl, merge)
        self._build()

    def _build(self):
        self._build_toolbar()
        self._build_canvas()

    # ── toolbar ───────────────────────────────────────────────────
    def _build_toolbar(self):
        tb = ctk.CTkFrame(self, fg_color=C["panel"], corner_radius=8, height=46)
        tb.pack(fill="x", padx=6, pady=(6,2))
        tb.pack_propagate(False)

        def btn(parent, text, cmd, fg=C["accent"], w=36):
            return ctk.CTkButton(parent, text=text, command=cmd, width=w, height=30,
                                 corner_radius=6, fg_color=fg,
                                 hover_color=C["accent2"],
                                 font=("Segoe UI", 13))

        btn(tb,"＋", self.zoom_in).pack(side="left", padx=4, pady=8)
        btn(tb,"－", self.zoom_out).pack(side="left", padx=(0,2), pady=8)
        btn(tb,"⊙", self.zoom_fit, fg=C["green"], w=36).pack(side="left", padx=2, pady=8)

        sep = ctk.CTkLabel(tb, text="│", text_color=C["muted"]); sep.pack(side="left", padx=6)

        self._grid_var = ctk.BooleanVar(value=True)
        ctk.CTkCheckBox(tb, text="Grid", variable=self._grid_var,
                        command=self._toggle_grid,
                        text_color=C["text"], font=("Segoe UI",12),
                        checkbox_width=18, checkbox_height=18).pack(side="left", padx=4)

        self._snap_var = ctk.BooleanVar(value=False)
        ctk.CTkCheckBox(tb, text="Snap", variable=self._snap_var,
                        command=lambda: setattr(self,"snap_grid",self._snap_var.get()),
                        text_color=C["text"], font=("Segoe UI",12),
                        checkbox_width=18, checkbox_height=18).pack(side="left", padx=4)

        self._stats  = ctk.CTkLabel(tb, text="", text_color=C["muted"], font=("Segoe UI",11))
        self._stats.pack(side="right", padx=10)
        self._zlabel = ctk.CTkLabel(tb, text="100%", text_color=C["accent"], font=("Segoe UI Bold",11))
        self._zlabel.pack(side="right", padx=4)

    def _build_canvas(self):
        wrap = ctk.CTkFrame(self, fg_color=C["bg"])
        wrap.pack(fill="both", expand=True, padx=6, pady=(0,6))

        self._hbar = tk.Scrollbar(wrap, orient="horizontal")
        self._hbar.pack(side="bottom", fill="x")
        self._vbar = tk.Scrollbar(wrap, orient="vertical")
        self._vbar.pack(side="right", fill="y")

        self.canvas = tk.Canvas(wrap, bg="#090b14",
                                xscrollcommand=self._hbar.set,
                                yscrollcommand=self._vbar.set,
                                highlightthickness=0, cursor="crosshair")
        self.canvas.pack(fill="both", expand=True)
        self._hbar.config(command=self.canvas.xview)
        self._vbar.config(command=self.canvas.yview)

        self.canvas.bind("<Button-1>",        self._on_click)
        self.canvas.bind("<B1-Motion>",       self._on_drag)
        self.canvas.bind("<ButtonRelease-1>", self._on_release)
        self.canvas.bind("<MouseWheel>",      lambda e: self.zoom_in() if e.delta>0 else self.zoom_out())
        self.canvas.bind("<Button-4>",        lambda e: self.zoom_in())
        self.canvas.bind("<Button-5>",        lambda e: self.zoom_out())

    # ── unit helpers ─────────────────────────────────────────────
    def _px(self, cm: float) -> float: return cm * CM_TO_PX * self.zoom

    # ── main redraw ──────────────────────────────────────────────
    def redraw(self, *_):
        c   = self.canvas
        c.delete("all")
        self._img_refs.clear()

        pad = self.PAD
        aw  = self._px(A4_W_CM)
        ah  = self._px(A4_H_CM)

        # Shadow + paper
        c.create_rectangle(pad+5, pad+5, pad+aw+5, pad+ah+5, fill=C["shadow"], outline="")
        c.create_rectangle(pad, pad, pad+aw, pad+ah, fill=C["paper"], outline="#9ca3af", width=1)

        if self.show_grid:
            self._draw_grid(pad, aw, ah)

        engine    = LayoutEngine(self.cfg)
        positions = engine.positions_cm()
        stats     = engine.stats()

        lw = self._px(self.cfg.label_width)
        lh = self._px(self.cfg.label_height)

        # Determine if we should render rich PIL labels (barcode/QR present)
        use_rich = (self.tmpl.barcode_enabled or self.tmpl.qr_enabled
                    or any(getattr(self.tmpl, f"line{n}_source") != "__static__"
                           for n in (1,2,3))
                    or any(getattr(self.tmpl, f"line{n}_static") for n in (1,2,3)))

        total_labels = stats["total"]
        rec_count    = self.merge.count if self.merge.has_data() else 0

        for ri, row in enumerate(positions):
            for ci, (xc, yc) in enumerate(row):
                xp = pad + self._px(xc)
                yp = pad + self._px(yc)
                sel = self.selected == (ri, ci)

                # Get record for this label slot
                flat_idx = ri * len(row) + ci
                if self.merge.has_data():
                    rec = self.merge.get_record(flat_idx)
                else:
                    rec = {}

                if use_rich and lw > 20 and lh > 12:
                    # PIL-rendered label
                    pil_img = self._renderer.render(
                        max(1, int(lw)), max(1, int(lh)),
                        record=rec, selected=sel)
                    tk_img  = ImageTk.PhotoImage(pil_img)
                    self._img_refs.append(tk_img)
                    c.create_image(xp, yp, anchor="nw", image=tk_img,
                                   tags=("label", f"lbl_{ri}_{ci}"))
                else:
                    # Fast canvas draw
                    fill = C["lbl_sel"] if sel else C["lbl_fill"]
                    bord = C["lbl_bord_s"] if sel else C["lbl_bord"]
                    bw   = 2 if sel else 1
                    c.create_rectangle(xp, yp, xp+lw, yp+lh,
                                       fill=fill, outline=bord, width=bw,
                                       tags=("label", f"lbl_{ri}_{ci}"))
                    if lw > 30 and lh > 10:
                        fsz = max(5, int(7 * self.zoom))
                        cx, cy = xp + lw/2, yp + lh/2
                        txt = (rec.get(self.tmpl.line1_source, self.tmpl.line1_static)
                               if self.tmpl.line1_source != "__static__"
                               else self.tmpl.line1_static) or self.cfg.label_name
                        c.create_text(cx, cy, text=txt,
                                      font=("Segoe UI", fsz, "bold"),
                                      fill="#1e3a5f", anchor="center",
                                      width=int(lw - 6))

        # Margin guide lines
        mgx = pad + self._px(self.cfg.side_margin + self.cfg.offset_x)
        mgy = pad + self._px(self.cfg.top_margin  + self.cfg.offset_y)
        c.create_line(mgx, pad, mgx, pad+ah, fill="#fbbf24", width=1, dash=(4,4))
        c.create_line(pad, mgy, pad+aw, mgy, fill="#fbbf24", width=1, dash=(4,4))

        c.config(scrollregion=(0, 0, aw+pad*2, ah+pad*2))

        merge_info = f"  │  Record {self.merge.current_idx+1}/{rec_count}" if rec_count else ""
        self._stats.configure(
            text=f"Cols:{stats['cols']}  Rows:{stats['rows']}  "
                 f"Total:{stats['total']}{merge_info}")
        self._zlabel.configure(text=f"{int(self.zoom*100)}%")

    def _draw_grid(self, pad, aw, ah):
        step = self._px(1.0)
        if step < 5: return
        x = pad
        while x <= pad+aw+0.5:
            self.canvas.create_line(x,pad, x,pad+ah, fill=C["grid_line"], width=1, dash=(2,6))
            x += step
        y = pad
        while y <= pad+ah+0.5:
            self.canvas.create_line(pad,y, pad+aw,y, fill=C["grid_line"], width=1, dash=(2,6))
            y += step

    # ── interaction ──────────────────────────────────────────────
    def _on_click(self, event):
        cx, cy  = self.canvas.canvasx(event.x), self.canvas.canvasy(event.y)
        pad     = self.PAD
        engine  = LayoutEngine(self.cfg)
        pos     = engine.positions_cm()
        lw, lh  = self._px(self.cfg.label_width), self._px(self.cfg.label_height)
        hit     = None
        for ri, row in enumerate(pos):
            for ci, (xc, yc) in enumerate(row):
                xp, yp = pad+self._px(xc), pad+self._px(yc)
                if xp<=cx<=xp+lw and yp<=cy<=yp+lh:
                    hit = (ri, ci); break
            if hit: break
        self.selected   = hit
        self._drag_org  = (cx, cy)
        self._cfg_bak   = self.cfg.copy()
        self.redraw()

    def _on_drag(self, event):
        if not self._drag_org or not self._cfg_bak: return
        cx, cy  = self.canvas.canvasx(event.x), self.canvas.canvasy(event.y)
        dx = (cx - self._drag_org[0]) / (CM_TO_PX * self.zoom)
        dy = (cy - self._drag_org[1]) / (CM_TO_PX * self.zoom)
        if self.snap_grid:
            dx, dy = round(dx*10)/10, round(dy*10)/10
        self.cfg.offset_x = round(self._cfg_bak.offset_x + dx, 4)
        self.cfg.offset_y = round(self._cfg_bak.offset_y + dy, 4)
        self.redraw()

    def _on_release(self, event):
        self._drag_org = self._cfg_bak = None

    # ── zoom ─────────────────────────────────────────────────────
    def zoom_in(self):  self.zoom=min(4.0, round(self.zoom+0.1,2)); self.redraw()
    def zoom_out(self): self.zoom=max(0.15,round(self.zoom-0.1,2)); self.redraw()
    def zoom_fit(self):
        self.canvas.update_idletasks()
        cw, ch = self.canvas.winfo_width(), self.canvas.winfo_height()
        zx = (cw-self.PAD*2)/(A4_W_CM*CM_TO_PX)
        zy = (ch-self.PAD*2)/(A4_H_CM*CM_TO_PX)
        self.zoom = max(0.15, round(min(zx,zy)*0.96,2))
        self.redraw()

    def _toggle_grid(self): self.show_grid=self._grid_var.get(); self.redraw()
    def invalidate_cache(self): LabelRenderer._barcode_cache.clear(); LabelRenderer._qr_cache.clear()


# ───────────────────────────────────────────────────────────────────
#  INPUT PANEL
# ───────────────────────────────────────────────────────────────────
class InputPanel(ctk.CTkScrollableFrame):
    """Left panel: all editable controls, grouped in sections."""

    def __init__(self, parent, cfg: LabelConfig, tmpl: LabelTemplate,
                 merge: MailMergeData, preview: PreviewPanel, **kw):
        super().__init__(parent, fg_color=C["panel"], corner_radius=12,
                         scrollbar_button_color=C["accent"], **kw)
        self.cfg     = cfg
        self.tmpl    = tmpl
        self.merge   = merge
        self.preview = preview
        self._vars   = {}          # field → (StringVar, type)
        self._col_combos = []      # list of CTkComboBox that show column names
        self._merge_info_lbl = None
        self._rec_lbl        = None
        self._build()

    # ── build all sections ────────────────────────────────────────
    def _build(self):
        self._hdr("⚙  Configuration", C["accent"])

        # ── 1. Preset selector ───────────────────────────────────
        self._section("Label Preset (NJ MPL)")
        self._preset_selector()

        # ── 2. Label info / dimensions ───────────────────────────
        self._section("Label Information")
        self._entry("Product Code", "product_code", str)
        self._entry("Label ID",     "label",        str)
        self._entry("Label Name",   "label_name",   str)

        self._section("Sheet Margins  (cm)")
        self._entry("Top Margin",  "top_margin",  float)
        self._entry("Side Margin", "side_margin", float)

        self._section("Label Size  (cm)")
        self._entry("Label Width",  "label_width",  float)
        self._entry("Label Height", "label_height", float)

        self._section("Spacing  (cm)")
        self._entry("Horizontal Gap", "h_gap", float)
        self._entry("Vertical Gap",   "v_gap", float)

        self._section("Manual Offset  (cm)")
        self._entry("Offset X", "offset_x", float)
        self._entry("Offset Y", "offset_y", float)

        # ── 3. Move pad ─────────────────────────────────────────
        self._section("Move / Nudge")
        self._move_pad()

        # ── 4. Row controls ──────────────────────────────────────
        self._section("Row Controls")
        self._row_buttons()

        # ── 5. Label template ────────────────────────────────────
        self._section("Label Content  (Text Lines)")
        self._template_lines()

        # ── 6. Barcode / QR ─────────────────────────────────────
        self._section("Barcode & QR Code")
        self._barcode_section()
        self._qr_section()

        # ── 7. Mail merge ────────────────────────────────────────
        self._section("Mail Merge  (Excel / CSV)")
        self._mail_merge_section()

        # ── 8. Export ────────────────────────────────────────────
        self._section("Export & Save")
        self._file_buttons()

    # ── widget helpers ────────────────────────────────────────────
    def _hdr(self, text, color):
        ctk.CTkLabel(self, text=text, font=("Segoe UI Bold", 15),
                     text_color=color).pack(anchor="w", padx=16, pady=(14,4))

    def _section(self, title):
        ctk.CTkFrame(self, fg_color=C["accent"], corner_radius=3, height=2).pack(
            fill="x", padx=12, pady=(10,1))
        ctk.CTkLabel(self, text=title.upper(), font=("Segoe UI", 10,"bold"),
                     text_color=C["accent"]).pack(anchor="w", padx=16, pady=(0,4))

    def _entry(self, label, field, typ):
        row = ctk.CTkFrame(self, fg_color="transparent")
        row.pack(fill="x", padx=14, pady=2)
        ctk.CTkLabel(row, text=label, width=130, anchor="w",
                     font=("Segoe UI",12), text_color=C["text"]).pack(side="left")
        var = tk.StringVar(value=str(getattr(self.cfg, field)))
        self._vars[field] = (var, typ)
        ctk.CTkEntry(row, textvariable=var, width=112, height=30,
                     font=("Segoe UI",12), fg_color=C["bg"],
                     border_color=C["border"], text_color=C["text"]).pack(side="right")
        var.trace_add("write", lambda *_: self._on_field(field))

    def _on_field(self, field):
        var, typ = self._vars[field]
        try:
            v = typ(var.get().strip())
            if typ is float and field in ("label_width","label_height","h_gap","v_gap",
                                          "top_margin","side_margin") and v < 0:
                return
            setattr(self.cfg, field, v)
            self.preview.redraw()
        except ValueError:
            pass

    def _label_btn(self, text, cmd, color, **kw):
        ctk.CTkButton(self, text=text, command=cmd, height=32, corner_radius=7,
                      font=("Segoe UI",12), fg_color=color,
                      hover_color=self._darken(color), **kw).pack(
            fill="x", padx=12, pady=2)

    @staticmethod
    def _darken(hex_color: str) -> str:
        """Return a slightly darker shade of a hex colour string."""
        h = hex_color.lstrip("#")
        r,g,b = int(h[0:2],16),int(h[2:4],16),int(h[4:6],16)
        return f"#{max(0,r-30):02x}{max(0,g-30):02x}{max(0,b-30):02x}"

    # ── preset selector ──────────────────────────────────────────
    def _preset_selector(self):
        frm = ctk.CTkFrame(self, fg_color="transparent")
        frm.pack(fill="x", padx=12, pady=4)
        self._preset_combo = ctk.CTkComboBox(
            frm, values=PRESET_NAMES, width=238, height=30,
            font=("Segoe UI",11), fg_color=C["bg"],
            border_color=C["border"], text_color=C["text"],
            button_color=C["accent"], dropdown_fg_color=C["panel2"],
            dropdown_text_color=C["text"])
        self._preset_combo.pack(side="left", padx=(0,4))
        # Try to pre-select 30L
        try:
            idx = next(i for i,p in enumerate(PRESET_CATALOGUE) if p["label"]=="30L")
            self._preset_combo.set(PRESET_NAMES[idx])
        except StopIteration:
            pass
        ctk.CTkButton(frm, text="Apply", width=60, height=30, corner_radius=6,
                      fg_color=C["green"], hover_color="#059669",
                      font=("Segoe UI",12),
                      command=self._apply_preset).pack(side="left")

    def _apply_preset(self):
        sel = self._preset_combo.get()
        try:
            idx   = PRESET_NAMES.index(sel)
            preset = PRESET_CATALOGUE[idx]
        except (ValueError, IndexError):
            return
        self.cfg.apply_preset(preset)
        # refresh entry widgets
        for field, (var, _) in self._vars.items():
            if hasattr(self.cfg, field):
                var.set(str(getattr(self.cfg, field)))
        self.preview.redraw()

    # ── move pad ─────────────────────────────────────────────────
    def _move_pad(self):
        cont = ctk.CTkFrame(self, fg_color="transparent")
        cont.pack(pady=4)
        bkw  = dict(width=38, height=38, corner_radius=8,
                    fg_color=C["accent"], hover_color=C["accent2"],
                    font=("Segoe UI",15))
        ckw  = dict(width=38, height=38, corner_radius=8,
                    fg_color=C["amber"],  hover_color="#d97706",
                    text_color="#000", font=("Segoe UI",13))
        grid_def = [("","↑",""),("←","●","→"),("","↓","")]
        cmds = {"↑":lambda:self._shift(0,-MOVE_STEP),"↓":lambda:self._shift(0,MOVE_STEP),
                "←":lambda:self._shift(-MOVE_STEP,0),"→":lambda:self._shift(MOVE_STEP,0),
                "●":self._reset_offset}
        for ri, row in enumerate(grid_def):
            fr = ctk.CTkFrame(cont, fg_color="transparent"); fr.pack()
            for ci, sym in enumerate(row):
                if sym == "":
                    ctk.CTkLabel(fr, text="", width=38, height=38).grid(row=0,column=ci,padx=2,pady=2)
                elif sym == "●":
                    ctk.CTkButton(fr, text=sym, command=cmds[sym], **ckw).grid(row=0,column=ci,padx=2,pady=2)
                else:
                    ctk.CTkButton(fr, text=sym, command=cmds[sym], **bkw).grid(row=0,column=ci,padx=2,pady=2)
        ctk.CTkLabel(cont, text=f"Step {MOVE_STEP} cm  │  ● resets offset",
                     font=("Segoe UI",10), text_color=C["muted"]).pack()

    def _shift(self, dx, dy):
        self.cfg.offset_x = round(self.cfg.offset_x + dx, 4)
        self.cfg.offset_y = round(self.cfg.offset_y + dy, 4)
        for f in ("offset_x","offset_y"):
            if f in self._vars: self._vars[f][0].set(str(getattr(self.cfg, f)))
        self.preview.redraw()

    def _reset_offset(self):
        self.cfg.offset_x = self.cfg.offset_y = 0.0
        for f in ("offset_x","offset_y"):
            if f in self._vars: self._vars[f][0].set("0.0")
        self.preview.redraw()

    # ── row controls ─────────────────────────────────────────────
    def _row_buttons(self):
        self._label_btn("＋  Add Label Row",    self._add_row,    C["green"])
        self._label_btn("－  Remove Label Row", self._remove_row, C["red"])
        self._label_btn("↺  Reset Layout",      self._reset_layout, C["amber"],
                        text_color="#000")

    def _add_row(self):
        self.cfg.top_margin = max(0.05, round(self.cfg.top_margin - self.cfg.v_gap, 4))
        if "top_margin" in self._vars: self._vars["top_margin"][0].set(str(self.cfg.top_margin))
        self.preview.redraw()

    def _remove_row(self):
        self.cfg.top_margin = round(self.cfg.top_margin + self.cfg.label_height + self.cfg.v_gap, 4)
        if "top_margin" in self._vars: self._vars["top_margin"][0].set(str(self.cfg.top_margin))
        self.preview.redraw()

    def _reset_layout(self):
        d = LabelConfig()
        for f in LabelConfig.DEFAULTS:
            setattr(self.cfg, f, getattr(d, f))
            if f in self._vars: self._vars[f][0].set(str(getattr(d, f)))
        self.preview.redraw()

    # ── label template: text lines ───────────────────────────────
    def _template_lines(self):
        for n in (1, 2, 3):
            frm = ctk.CTkFrame(self, fg_color=C["panel2"], corner_radius=6)
            frm.pack(fill="x", padx=12, pady=3)
            ctk.CTkLabel(frm, text=f"Line {n}", width=48, anchor="w",
                         font=("Segoe UI",11,"bold"), text_color=C["text"]).grid(
                row=0, column=0, padx=6, pady=6, sticky="w")

            # Source combobox
            src_var = tk.StringVar(value="__static__")
            src_cb  = ctk.CTkComboBox(
                frm, variable=src_var,
                values=["__static__"], width=130, height=26,
                font=("Segoe UI",10), fg_color=C["bg"],
                border_color=C["border"], text_color=C["text"],
                button_color=C["accent2"], dropdown_fg_color=C["panel2"],
                dropdown_text_color=C["text"])
            src_cb.grid(row=0, column=1, padx=4, pady=6)
            self._col_combos.append(src_cb)

            # Static text entry
            stat_var = tk.StringVar(value=getattr(self.tmpl, f"line{n}_static"))
            stat_ent = ctk.CTkEntry(frm, textvariable=stat_var, width=130, height=26,
                                    font=("Segoe UI",10), fg_color=C["bg"],
                                    border_color=C["border"], text_color=C["text"],
                                    placeholder_text="Static text…")
            stat_ent.grid(row=0, column=2, padx=(4,6), pady=6)

            # Font size spinner (small entry)
            fsz_var = tk.StringVar(value=str(getattr(self.tmpl, f"line{n}_fontsize")))
            fsz_ent = ctk.CTkEntry(frm, textvariable=fsz_var, width=38, height=26,
                                   font=("Segoe UI",10), fg_color=C["bg"],
                                   border_color=C["border"], text_color=C["text"])
            fsz_ent.grid(row=0, column=3, padx=(0,4), pady=6)
            ctk.CTkLabel(frm, text="pt", font=("Segoe UI",9),
                         text_color=C["muted"]).grid(row=0,column=4,padx=(0,4))

            _n = n   # capture loop variable
            def _mk_src_cb(src_v, stat_v, n_=_n):
                def _cb(*_):
                    setattr(self.tmpl, f"line{n_}_source", src_v.get())
                    setattr(self.tmpl, f"line{n_}_static", stat_v.get())
                    self.preview.redraw()
                return _cb
            cb_fn = _mk_src_cb(src_var, stat_var)
            src_var.trace_add("write", cb_fn)
            stat_var.trace_add("write", cb_fn)

            def _mk_fsz_cb(fsz_v, n_=_n):
                def _cb(*_):
                    try:
                        setattr(self.tmpl, f"line{n_}_fontsize", max(4, int(fsz_v.get())))
                        self.preview.invalidate_cache()
                        self.preview.redraw()
                    except ValueError:
                        pass
                return _cb
            fsz_var.trace_add("write", _mk_fsz_cb(fsz_var))

    # ── barcode section ──────────────────────────────────────────
    def _barcode_section(self):
        frm = ctk.CTkFrame(self, fg_color=C["panel2"], corner_radius=6)
        frm.pack(fill="x", padx=12, pady=3)

        bc_en = ctk.BooleanVar(value=self.tmpl.barcode_enabled)
        ctk.CTkCheckBox(frm, text="Enable Barcode", variable=bc_en,
                        text_color=C["text"], font=("Segoe UI",12),
                        checkbox_width=18, checkbox_height=18).pack(anchor="w",padx=8,pady=(6,2))

        inner = ctk.CTkFrame(frm, fg_color="transparent")
        inner.pack(fill="x", padx=8, pady=(0,6))

        # Barcode type
        ctk.CTkLabel(inner, text="Type:", width=42, anchor="w",
                     font=("Segoe UI",11), text_color=C["muted"]).grid(row=0,column=0,padx=2)
        bc_type = ctk.CTkComboBox(inner, values=BARCODE_TYPES, width=100, height=26,
                                   font=("Segoe UI",10), fg_color=C["bg"],
                                   border_color=C["border"], text_color=C["text"],
                                   button_color=C["accent2"], dropdown_fg_color=C["panel2"],
                                   dropdown_text_color=C["text"])
        bc_type.set(self.tmpl.barcode_type)
        bc_type.grid(row=0, column=1, padx=4)

        # Source
        ctk.CTkLabel(inner, text="Source:", width=52, anchor="w",
                     font=("Segoe UI",11), text_color=C["muted"]).grid(row=1,column=0,padx=2,pady=4)
        bc_src = ctk.CTkComboBox(inner, values=["__static__"], width=140, height=26,
                                  font=("Segoe UI",10), fg_color=C["bg"],
                                  border_color=C["border"], text_color=C["text"],
                                  button_color=C["accent2"], dropdown_fg_color=C["panel2"],
                                  dropdown_text_color=C["text"])
        bc_src.set("__static__")
        bc_src.grid(row=1, column=1, padx=4)
        self._col_combos.append(bc_src)

        # Static value
        bc_stat = ctk.StringVar(value=self.tmpl.barcode_static)
        ctk.CTkEntry(inner, textvariable=bc_stat, width=180, height=26,
                     font=("Segoe UI",10), fg_color=C["bg"],
                     border_color=C["border"], text_color=C["text"],
                     placeholder_text="Static barcode value…").grid(row=2,column=0,columnspan=2,padx=2,pady=2)

        def _bc_changed(*_):
            self.tmpl.barcode_enabled = bc_en.get()
            self.tmpl.barcode_type    = bc_type.get()
            self.tmpl.barcode_source  = bc_src.get()
            self.tmpl.barcode_static  = bc_stat.get()
            self.preview.invalidate_cache()
            self.preview.redraw()

        bc_en.trace_add("write", _bc_changed)
        bc_type.configure(command=lambda _: _bc_changed())
        bc_src.configure(command=lambda _: _bc_changed())
        bc_stat.trace_add("write", _bc_changed)

        if not BARCODE_AVAILABLE:
            ctk.CTkLabel(frm, text="⚠ Install: pip install python-barcode",
                         font=("Segoe UI",9), text_color=C["amber"]).pack(anchor="w",padx=8,pady=(0,4))

    # ── QR section ───────────────────────────────────────────────
    def _qr_section(self):
        frm = ctk.CTkFrame(self, fg_color=C["panel2"], corner_radius=6)
        frm.pack(fill="x", padx=12, pady=3)

        qr_en = ctk.BooleanVar(value=self.tmpl.qr_enabled)
        ctk.CTkCheckBox(frm, text="Enable QR Code", variable=qr_en,
                        text_color=C["text"], font=("Segoe UI",12),
                        checkbox_width=18, checkbox_height=18).pack(anchor="w",padx=8,pady=(6,2))

        inner = ctk.CTkFrame(frm, fg_color="transparent")
        inner.pack(fill="x", padx=8, pady=(0,6))

        ctk.CTkLabel(inner, text="Source:", width=52, anchor="w",
                     font=("Segoe UI",11), text_color=C["muted"]).grid(row=0,column=0,padx=2)
        qr_src = ctk.CTkComboBox(inner, values=["__static__"], width=140, height=26,
                                  font=("Segoe UI",10), fg_color=C["bg"],
                                  border_color=C["border"], text_color=C["text"],
                                  button_color=C["accent2"], dropdown_fg_color=C["panel2"],
                                  dropdown_text_color=C["text"])
        qr_src.set("__static__")
        qr_src.grid(row=0, column=1, padx=4)
        self._col_combos.append(qr_src)

        qr_stat = ctk.StringVar(value=self.tmpl.qr_static)
        ctk.CTkEntry(inner, textvariable=qr_stat, width=180, height=26,
                     font=("Segoe UI",10), fg_color=C["bg"],
                     border_color=C["border"], text_color=C["text"],
                     placeholder_text="Static QR value / URL…").grid(row=1,column=0,columnspan=2,padx=2,pady=4)

        def _qr_changed(*_):
            self.tmpl.qr_enabled = qr_en.get()
            self.tmpl.qr_source  = qr_src.get()
            self.tmpl.qr_static  = qr_stat.get()
            self.preview.invalidate_cache()
            self.preview.redraw()

        qr_en.trace_add("write", _qr_changed)
        qr_src.configure(command=lambda _: _qr_changed())
        qr_stat.trace_add("write", _qr_changed)

        if not QRCODE_AVAILABLE:
            ctk.CTkLabel(frm, text="⚠ Install: pip install qrcode[pil]",
                         font=("Segoe UI",9), text_color=C["amber"]).pack(anchor="w",padx=8,pady=(0,4))

    # ── mail merge section ───────────────────────────────────────
    def _mail_merge_section(self):
        # File loader buttons
        row = ctk.CTkFrame(self, fg_color="transparent")
        row.pack(fill="x", padx=12, pady=4)
        ctk.CTkButton(row, text="📊 Load Excel", command=self._load_excel,
                      height=30, corner_radius=7, font=("Segoe UI",12),
                      fg_color="#16a34a", hover_color="#15803d",
                      width=130).pack(side="left", padx=(0,6))
        ctk.CTkButton(row, text="📄 Load CSV",   command=self._load_csv,
                      height=30, corner_radius=7, font=("Segoe UI",12),
                      fg_color=C["sky"], hover_color="#0284c7",
                      width=120).pack(side="left")

        # Info label
        self._merge_info_lbl = ctk.CTkLabel(self, text="No file loaded",
                                             font=("Segoe UI",11),
                                             text_color=C["muted"])
        self._merge_info_lbl.pack(anchor="w", padx=16, pady=(2,4))

        # Record navigator
        nav = ctk.CTkFrame(self, fg_color=C["panel2"], corner_radius=8)
        nav.pack(fill="x", padx=12, pady=4)

        nkw = dict(width=36, height=30, corner_radius=6,
                   font=("Segoe UI",13), fg_color=C["accent2"])
        ctk.CTkButton(nav, text="|◀", command=lambda:self._nav(0),    **nkw).pack(side="left",padx=4,pady=6)
        ctk.CTkButton(nav, text="◀",  command=lambda:self._nav(-1),   **nkw).pack(side="left",padx=2,pady=6)
        self._rec_lbl = ctk.CTkLabel(nav, text="– / –",
                                     font=("Segoe UI",11), text_color=C["text"])
        self._rec_lbl.pack(side="left", expand=True)
        ctk.CTkButton(nav, text="▶",  command=lambda:self._nav(+1),   **nkw).pack(side="right",padx=2,pady=6)
        ctk.CTkButton(nav, text="▶|", command=lambda:self._nav(99999),**nkw).pack(side="right",padx=4,pady=6)

        # Current record field viewer
        self._record_viewer = ctk.CTkTextbox(self, height=80, font=("Courier",10),
                                              fg_color=C["bg"], text_color=C["text"],
                                              border_color=C["border"], corner_radius=6)
        self._record_viewer.pack(fill="x", padx=12, pady=4)
        self._record_viewer.configure(state="disabled")

        # All records export button
        self._label_btn("🖨  Export All Records → PDF", self._export_all_pdf, C["accent"])
        self._label_btn("🗑  Clear Merge Data",          self._clear_merge,   C["red"])

    def _update_merge_ui(self):
        """Refresh merge info label, record navigator, column dropdowns."""
        m = self.merge
        if m.has_data():
            fname = os.path.basename(m.source_path)
            self._merge_info_lbl.configure(
                text=f"✔  {fname}  ({m.count} records, {len(m.headers)} cols)",
                text_color=C["green"])
        else:
            self._merge_info_lbl.configure(text="No file loaded", text_color=C["muted"])

        self._update_rec_lbl()
        self._update_col_combos()
        self._show_current_record()
        self.preview.redraw()

    def _update_rec_lbl(self):
        m = self.merge
        if m.has_data():
            self._rec_lbl.configure(text=f"{m.current_idx+1} / {m.count}")
        else:
            self._rec_lbl.configure(text="– / –")

    def _update_col_combos(self):
        opts = self.merge.column_options()
        for cb in self._col_combos:
            cb.configure(values=opts)

    def _show_current_record(self):
        self._record_viewer.configure(state="normal")
        self._record_viewer.delete("1.0", "end")
        rec = self.merge.get_record(self.merge.current_idx)
        if rec:
            for k, v in rec.items():
                self._record_viewer.insert("end", f"{k}: {v}\n")
        self._record_viewer.configure(state="disabled")

    def _nav(self, delta):
        m = self.merge
        if not m.has_data(): return
        if delta == 0:
            m.current_idx = 0
        elif delta == 99999:
            m.current_idx = m.count - 1
        else:
            m.current_idx = max(0, min(m.count-1, m.current_idx + delta))
        self._update_rec_lbl()
        self._show_current_record()
        self.preview.redraw()

    def _load_excel(self):
        path = filedialog.askopenfilename(
            filetypes=[("Excel files","*.xlsx *.xls"),("All files","*.*")],
            title="Load Excel file")
        if not path: return
        try:
            self.merge.load_excel(path)
            self._update_merge_ui()
        except Exception as e:
            messagebox.showerror("Load Error", str(e))

    def _load_csv(self):
        path = filedialog.askopenfilename(
            filetypes=[("CSV files","*.csv"),("All files","*.*")],
            title="Load CSV file")
        if not path: return
        try:
            self.merge.load_csv(path)
            self._update_merge_ui()
        except Exception as e:
            messagebox.showerror("Load Error", str(e))

    def _clear_merge(self):
        self.merge.__init__()
        self._update_merge_ui()

    # ── file operations ──────────────────────────────────────────
    def _file_buttons(self):
        self._label_btn("🖨  Save as PDF",      self._save_pdf,    "#7c3aed")
        self._label_btn("🖼  Export PNG",        self._export_png,  C["sky"])
        self._label_btn("💾  Save Config (JSON)",self._save_config, C["accent2"])
        self._label_btn("📂  Load Config",       self._load_config, "#374151")

    def _save_pdf(self):
        if not REPORTLAB_AVAILABLE:
            messagebox.showerror("Missing Library","ReportLab not installed.\npip install reportlab"); return
        path = filedialog.asksaveasfilename(
            defaultextension=".pdf", filetypes=[("PDF","*.pdf")],
            initialfile=f"{self.cfg.product_code}_{self.cfg.label}.pdf")
        if not path: return
        try:
            records = self.merge.records if self.merge.has_data() else [{}]
            ExportEngine.to_pdf(self.cfg, self.tmpl, self.merge, records, path)
            messagebox.showinfo("Saved", f"PDF saved:\n{path}")
        except Exception as e:
            messagebox.showerror("Export Error", str(e))

    def _export_png(self):
        path = filedialog.asksaveasfilename(
            defaultextension=".png", filetypes=[("PNG","*.png")],
            initialfile=f"{self.cfg.product_code}_{self.cfg.label}.png")
        if not path: return
        try:
            records = self.merge.records if self.merge.has_data() else [{}]
            renderer = LabelRenderer(self.cfg, self.tmpl, self.merge)
            img = renderer.render_sheet(records, dpi=300)
            img.save(path, dpi=(300,300))
            messagebox.showinfo("Exported", f"PNG saved:\n{path}")
        except Exception as e:
            messagebox.showerror("Export Error", str(e))

    def _export_all_pdf(self):
        if not self.merge.has_data():
            messagebox.showwarning("No Data", "Load a mail merge file first."); return
        if not REPORTLAB_AVAILABLE:
            messagebox.showerror("Missing Library","ReportLab not installed."); return
        path = filedialog.asksaveasfilename(
            defaultextension=".pdf", filetypes=[("PDF","*.pdf")],
            initialfile=f"{self.cfg.product_code}_merge_all.pdf")
        if not path: return
        try:
            ExportEngine.to_pdf(self.cfg, self.tmpl, self.merge,
                                self.merge.records, path)
            messagebox.showinfo("Done",
                                f"Exported {self.merge.count} records to:\n{path}")
        except Exception as e:
            messagebox.showerror("Export Error", str(e))

    def _save_config(self):
        path = filedialog.asksaveasfilename(
            defaultextension=".json", filetypes=[("JSON","*.json")],
            initialfile=f"{self.cfg.product_code}_config.json")
        if not path: return
        try:
            data = {"layout": self.cfg.to_dict(), "template": self.tmpl.to_dict()}
            with open(path,"w") as f: json.dump(data, f, indent=4)
            messagebox.showinfo("Saved", f"Config saved:\n{path}")
        except Exception as e:
            messagebox.showerror("Save Error", str(e))

    def _load_config(self):
        path = filedialog.askopenfilename(filetypes=[("JSON","*.json")])
        if not path: return
        try:
            with open(path) as f: data = json.load(f)
            new_cfg  = LabelConfig.from_dict(data.get("layout", {}))
            new_tmpl = LabelTemplate.from_dict(data.get("template", {}))
            for k in LabelConfig.DEFAULTS:
                setattr(self.cfg, k, getattr(new_cfg, k))
                if k in self._vars: self._vars[k][0].set(str(getattr(new_cfg, k)))
            for k in LabelTemplate.DEFAULTS:
                setattr(self.tmpl, k, getattr(new_tmpl, k))
            self.preview.invalidate_cache()
            self.preview.redraw()
            messagebox.showinfo("Loaded","Configuration loaded.")
        except Exception as e:
            messagebox.showerror("Load Error", str(e))


# ───────────────────────────────────────────────────────────────────
#  EXPORT ENGINE
# ───────────────────────────────────────────────────────────────────
class ExportEngine:
    """PDF and PNG export using ReportLab and Pillow."""

    @staticmethod
    def to_pdf(cfg: LabelConfig, tmpl: LabelTemplate, merge: MailMergeData,
               records: list[dict], path: str):
        """
        Generate multi-page PDF.
        records can be [] (single-page blank labels) or a list of dicts.
        """
        if not REPORTLAB_AVAILABLE:
            raise RuntimeError("ReportLab not installed.")

        renderer  = LabelRenderer(cfg, tmpl, merge)
        engine    = LayoutEngine(cfg)
        positions = engine.positions_cm()
        if not positions:
            raise ValueError("No labels fit on the page with current settings.")

        labels_per_page = sum(len(r) for r in positions)
        rl_pdf          = rl_canvas.Canvas(path, pagesize=RL_A4)
        aw, ah          = RL_A4
        lw_pt           = cfg.label_width  * rl_cm
        lh_pt           = cfg.label_height * rl_cm

        # Render at 150 DPI for PDF embedding
        RENDER_DPI = 150
        scale_px   = RENDER_DPI / 2.54

        rec_idx    = 0
        total_recs = max(1, len(records))

        while rec_idx < total_recs:
            # Fill one page
            for row in positions:
                for (xc, yc) in row:
                    rec   = records[rec_idx % total_recs] if records else {}
                    w_px  = max(1, int(cfg.label_width  * scale_px))
                    h_px  = max(1, int(cfg.label_height * scale_px))
                    pil   = renderer.render(w_px, h_px, record=rec)

                    # Convert to reportlab-compatible
                    buf   = io.BytesIO()
                    pil.save(buf, format="PNG")
                    buf.seek(0)

                    x_pt  = xc * rl_cm
                    y_pt  = ah - yc * rl_cm - lh_pt
                    rl_pdf.drawImage(ImageReader(buf), x_pt, y_pt, lw_pt, lh_pt)
                    rec_idx += 1
                    if rec_idx >= total_recs:
                        break
                if rec_idx >= total_recs:
                    break

            rl_pdf.showPage()

            # If no merge data, one page only
            if not records:
                break

        rl_pdf.save()


# ───────────────────────────────────────────────────────────────────
#  STATUS BAR
# ───────────────────────────────────────────────────────────────────
class StatusBar(ctk.CTkFrame):
    def __init__(self, parent, **kw):
        super().__init__(parent, height=26, fg_color="#08090f",
                         corner_radius=0, **kw)
        self.pack_propagate(False)

        libs = []
        if REPORTLAB_AVAILABLE: libs.append("✔ ReportLab")
        else:                   libs.append("✘ ReportLab")
        if OPENPYXL_AVAILABLE:  libs.append("✔ openpyxl")
        else:                   libs.append("✘ openpyxl")
        if BARCODE_AVAILABLE:   libs.append("✔ barcode")
        else:                   libs.append("✘ barcode")
        if QRCODE_AVAILABLE:    libs.append("✔ qrcode")
        else:                   libs.append("✘ qrcode")

        ctk.CTkLabel(self, text=f"  {APP_TITLE} v{APP_VERSION}  │  A4 {A4_W_CM}×{A4_H_CM}cm",
                     font=("Segoe UI",10), text_color=C["muted"]).pack(side="left",padx=8)
        ctk.CTkLabel(self, text="  │  ".join(libs),
                     font=("Segoe UI",10), text_color=C["muted"]).pack(side="right",padx=10)


# ───────────────────────────────────────────────────────────────────
#  MAIN APPLICATION WINDOW
# ───────────────────────────────────────────────────────────────────
class StickerDesignerApp(ctk.CTk):
    """
    Root window. Layout:
      [Header]
      [InputPanel (left, 295 px)] [PreviewPanel (right, expands)]
      [StatusBar]
    """

    def __init__(self):
        super().__init__()
        ctk.set_appearance_mode("dark")
        ctk.set_default_color_theme("blue")

        self.title(APP_TITLE)
        self.geometry("1380x860")
        self.minsize(960, 620)
        self.configure(fg_color=C["bg"])

        # ── shared models ────────────────────────────────────────
        self.cfg   = LabelConfig()
        self.tmpl  = LabelTemplate()
        self.merge = MailMergeData()

        # ── build UI (order matters for self.inputs reference fix)
        self._build_header_placeholder()    # placeholder first
        self._build_body()                  # creates self.preview & self.inputs
        self._build_header_buttons()        # now safe to reference self.inputs
        self._build_status()
        self._bind_shortcuts()

        self.after(300, self.preview.zoom_fit)

    # ── header ────────────────────────────────────────────────────
    def _build_header_placeholder(self):
        self._hdr = ctk.CTkFrame(self, fg_color=C["panel"], height=58, corner_radius=0)
        self._hdr.pack(fill="x")
        self._hdr.pack_propagate(False)
        ctk.CTkLabel(self._hdr,
                     text="🏷  Sticker Layout Designer",
                     font=("Segoe UI Bold", 22), text_color=C["accent"]).pack(
            side="left", padx=20, pady=10)
        ctk.CTkLabel(self._hdr, text=f"v{APP_VERSION}",
                     font=("Segoe UI",11), text_color=C["muted"]).pack(side="left")

    def _build_header_buttons(self):
        """Called AFTER self.inputs exists."""
        qkw = dict(height=34, corner_radius=8, font=("Segoe UI",12), width=110)
        ctk.CTkButton(self._hdr, text="↺  Reset All",
                      fg_color=C["amber"], hover_color="#d97706", text_color="#000",
                      command=self._full_reset, **qkw).pack(side="right",padx=8,pady=10)
        ctk.CTkButton(self._hdr, text="🖨  PDF",
                      fg_color=C["accent"], hover_color=C["accent2"],
                      command=self.inputs._save_pdf, **qkw).pack(side="right",padx=4,pady=10)
        ctk.CTkButton(self._hdr, text="🖼  PNG",
                      fg_color=C["sky"], hover_color="#0284c7",
                      command=self.inputs._export_png, **qkw).pack(side="right",padx=4,pady=10)

    # ── body ──────────────────────────────────────────────────────
    def _build_body(self):
        body = ctk.CTkFrame(self, fg_color=C["bg"])
        body.pack(fill="both", expand=True, padx=6, pady=(0,4))
        body.grid_columnconfigure(1, weight=1)
        body.grid_rowconfigure(0, weight=1)

        # Preview must be created before InputPanel (InputPanel receives preview ref)
        self.preview = PreviewPanel(body, self.cfg, self.tmpl, self.merge)
        self.preview.grid(row=0, column=1, sticky="nsew", padx=(4,0))

        self.inputs = InputPanel(body, self.cfg, self.tmpl, self.merge,
                                  self.preview, width=295)
        self.inputs.grid(row=0, column=0, sticky="nsew", padx=(0,4))

    def _build_status(self):
        StatusBar(self).pack(fill="x", side="bottom")

    # ── keyboard shortcuts ────────────────────────────────────────
    def _bind_shortcuts(self):
        self.bind("<Control-s>",     lambda _: self.inputs._save_config())
        self.bind("<Control-o>",     lambda _: self.inputs._load_config())
        self.bind("<Control-p>",     lambda _: self.inputs._save_pdf())
        self.bind("<Control-e>",     lambda _: self.inputs._export_png())
        self.bind("<Control-equal>", lambda _: self.preview.zoom_in())
        self.bind("<Control-minus>", lambda _: self.preview.zoom_out())
        self.bind("<Control-0>",     lambda _: self.preview.zoom_fit())
        self.bind("<Up>",    lambda _: self.inputs._shift(0, -MOVE_STEP))
        self.bind("<Down>",  lambda _: self.inputs._shift(0, +MOVE_STEP))
        self.bind("<Left>",  lambda _: self.inputs._shift(-MOVE_STEP, 0))
        self.bind("<Right>", lambda _: self.inputs._shift(+MOVE_STEP, 0))

    def _full_reset(self):
        if messagebox.askyesno("Reset", "Reset all settings to defaults?"):
            self.inputs._reset_layout()


# ───────────────────────────────────────────────────────────────────
if __name__ == "__main__":
    app = StickerDesignerApp()
    app.mainloop()
