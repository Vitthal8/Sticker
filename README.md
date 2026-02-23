[README.md](https://github.com/user-attachments/files/25488542/README.md)
# 🏷 Sticker Layout Designer  v2.0
### Professional Desktop Label Design Tool

---

## 🚀 Installation

```bash
# 1. Create a virtual environment (recommended)
python -m venv .venv
.venv\Scripts\activate          # Windows
source .venv/bin/activate        # macOS / Linux

# 2. Install all dependencies
pip install -r requirements.txt

# 3. Run the application
python sticker_designer.py
```

---

## 📦 Dependencies

| Package          | Purpose                           |
|------------------|-----------------------------------|
| `customtkinter`  | Modern dark-mode UI               |
| `Pillow`         | Label rendering & PNG export      |
| `reportlab`      | PDF export (print-ready)          |
| `openpyxl`       | Excel (.xlsx) mail-merge          |
| `python-barcode` | Code128, EAN-13, Code39, …        |
| `qrcode[pil]`    | QR code generation                |

All except `customtkinter` and `Pillow` are optional — the app degrades gracefully if they're missing.

---

## 🖥 Interface Overview

```
┌─────────────────────────────────────────────────────────────────────────┐
│  🏷  Sticker Layout Designer  v2.0           [PNG] [PDF] [Reset All]    │
├────────────────────┬────────────────────────────────────────────────────┤
│  ⚙ CONFIGURATION  │  [＋][－][⊙]   ☑ Grid  ☑ Snap      100%  Stats   │
│                    │                                                     │
│  LABEL PRESET      │  ┌───────────────────────────────────────────┐     │
│  [30L ▼] [Apply]   │  │  ░░░░░░ Paper shadow                      │     │
│                    │  │  ┌──────────┐ ┌──────────┐ ┌──────────┐  │     │
│  LABEL INFORMATION │  │  │ NJ MPL   │ │ NJ MPL   │ │ NJ MPL   │  │     │
│  Product Code      │  │  │ 7128030  │ │ 7128030  │ │ 7128030  │  │     │
│  Label ID          │  │  └──────────┘ └──────────┘ └──────────┘  │     │
│  Label Name        │  │  ...  (live preview, click to select)     │     │
│                    │  └───────────────────────────────────────────┘     │
│  SHEET MARGINS     │                                                     │
│  LABEL SIZE        │                                                     │
│  SPACING           │                                                     │
│  MANUAL OFFSET     │                                                     │
│                    │                                                     │
│  MOVE / NUDGE      │                                                     │
│  [↑][←][●][→][↓]  │                                                     │
│                    │                                                     │
│  ROW CONTROLS      │                                                     │
│  [+ Add Row]       │                                                     │
│  [- Remove Row]    │                                                     │
│  [↺ Reset]         │                                                     │
│                    │                                                     │
│  LABEL CONTENT     │                                                     │
│  Line 1  [src▼] [text]  [8pt]                                           │
│  Line 2  [src▼] [text]  [7pt]                                           │
│  Line 3  [src▼] [text]  [6pt]                                           │
│                    │                                                     │
│  BARCODE & QR      │                                                     │
│  ☐ Barcode  type▼  │                                                     │
│  ☐ QR Code  src▼   │                                                     │
│                    │                                                     │
│  MAIL MERGE        │                                                     │
│  [📊 Excel][📄 CSV]│                                                     │
│  |◀ ◀  1/50  ▶ ▶|  │                                                     │
│  [🖨 Export All PDF]│                                                     │
│                    │                                                     │
│  EXPORT & SAVE     │                                                     │
│  [🖨 PDF][🖼 PNG]  │                                                     │
│  [💾 Save][📂 Load]│                                                     │
├────────────────────┴────────────────────────────────────────────────────┤
│  Sticker Layout Designer v2.0  │  ✔ ReportLab  ✔ openpyxl  ✔ barcode   │
└─────────────────────────────────────────────────────────────────────────┘
```

---

## ✨ Feature Reference

### 1 — Label Presets
Click the dropdown at the top of the left panel.  All 25 NJ MPL label types are pre-loaded:

| Label | Size (mm)    | Labels/sheet |
|-------|-------------|--------------|
| 01P   | 210 × 288   | 1            |
| 02L   | 200 × 146   | 2            |
| 04P   | 100 × 145   | 4            |
| 06L   | 99 × 93     | 6            |
| 08L   | 100 × 72    | 8            |
| 10L   | 105 × 57    | 10           |
| 12L   | 100 × 44    | 12           |
| 16L   | 99 × 34     | 16           |
| 21L   | 63.5 × 38   | 21           |
| 24L   | 64 × 34     | 24           |
| **30L** | **67 × 27.5** | **30**   |
| 30P   | 39 × 47.5   | 30           |
| 40L   | 39 × 35     | 40           |
| 48L   | 48 × 24     | 48           |
| 65L   | 38 × 21     | 65           |
| 84L   | 46 × 11     | 84           |
| 110L  | 35 × 10     | 110          |
| … and more |       |              |

Clicking **Apply** auto-fills all dimension and margin fields and redraws the preview.

---

### 2 — Label Content (Text Lines)
Each label supports **3 independent text lines**.  For each line:
- **Source** dropdown: `__static__` (fixed text) **or** any Excel/CSV column name
- **Text** field: the static value if source = `__static__`
- **Font size** (pt): adjust per line

---

### 3 — Barcode Support
Enable the **Barcode** checkbox to add a barcode strip at the bottom of each label.

| Setting       | Options                                |
|---------------|----------------------------------------|
| **Type**      | `code128`, `ean13`, `ean8`, `code39`, `upca` |
| **Source**    | Static value or Excel/CSV column       |

> Code128 is recommended — it accepts any alphanumeric string.  
> EAN-13 requires exactly 12 or 13 digits.

---

### 4 — QR Code Support
Enable the **QR Code** checkbox to embed a QR code on the right side of each label.

- Source can be static text or any Excel/CSV column (URLs, serial numbers, etc.)

---

### 5 — Mail Merge

**Loading data:**
- Click **📊 Load Excel** to load `.xlsx` files  
- Click **📄 Load CSV** to load `.csv` files

**Column mapping:**
- Once loaded, all **Source** dropdowns in the Label Content / Barcode / QR sections automatically populate with the column names from your file.
- Select a column name to pull that field's value into the label.

**Record navigation:**
```
|◀   First record
◀    Previous record
▶    Next record
▶|   Last record
```
The preview updates in real-time showing the current record's data on all visible labels.  Labels on the canvas cycle through records: label 1 = record 1, label 2 = record 2, etc.

**Export all records:**
- Click **🖨 Export All Records → PDF** to generate a complete merged PDF.
- Records fill labels sequentially; new A4 pages are created automatically.
- Example: 50 records on a 30L sheet = 2 pages (30 + 20 labels).

---

### 6 — Zoom Controls

| Control          | Action          |
|------------------|-----------------|
| **＋** button    | Zoom in +10%    |
| **－** button    | Zoom out −10%   |
| **⊙** button    | Fit to window   |
| Mouse wheel      | Zoom in/out     |
| `Ctrl + =`       | Zoom in         |
| `Ctrl + −`       | Zoom out        |
| `Ctrl + 0`       | Fit to window   |

---

### 7 — Move / Nudge
```
    [ ↑ ]
[ ← ][ ● ][ → ]   ● = Reset offsets to 0
    [ ↓ ]
```
Step size: **0.05 cm** per click.
Keyboard arrow keys also move the layout (works even without clicking the pad).

You can also **drag the label grid** directly on the preview canvas.

**Snap to grid** checkbox snaps drag movements to 0.1 cm increments.

---

### 8 — Export Options

| Button              | Output          | Notes                          |
|---------------------|-----------------|--------------------------------|
| 🖨 Save as PDF       | `.pdf`          | Vector + embedded label images |
| 🖼 Export PNG        | `.png` 300 DPI  | High-res raster sheet          |
| 💾 Save Config      | `.json`         | Layout + template settings     |
| 📂 Load Config      | `.json`         | Restore saved configuration    |
| 🖨 Export All → PDF  | `.pdf`          | All merge records, multi-page  |

---

### 9 — Keyboard Shortcuts

| Shortcut       | Action                |
|----------------|-----------------------|
| `Ctrl + S`     | Save config (JSON)    |
| `Ctrl + O`     | Load config (JSON)    |
| `Ctrl + P`     | Export PDF            |
| `Ctrl + E`     | Export PNG            |
| `Ctrl + =`     | Zoom in               |
| `Ctrl + -`     | Zoom out              |
| `Ctrl + 0`     | Fit to window         |
| `↑ ↓ ← →`     | Nudge layout (0.05cm) |

---

## 🔧 Troubleshooting

**`AttributeError: '_tkinter.tkapp' object has no attribute 'inputs'`**  
→ Fixed in v2.0. Header buttons are now wired *after* `self.inputs` is created.

**Missing library warnings in status bar**  
→ Install the missing packages: `pip install -r requirements.txt`

**Barcode shows grey placeholder**  
→ Run `pip install python-barcode` and restart the app.

**QR shows grey placeholder**  
→ Run `pip install "qrcode[pil]"` and restart the app.

**Excel file not loading**  
→ Run `pip install openpyxl`.  `.xls` (old format) is not supported — save as `.xlsx` first.

**PDF has blurry labels**  
→ Normal for the current PIL-embedded approach. For pure-vector PDF, contact your integrator.

---

## 📁 File Structure

```
sticker_designer_v2/
├── sticker_designer.py    # Complete single-file application (1459 lines)
├── requirements.txt       # Python dependencies
└── README.md              # This file
```

---

## 🏗 Architecture

```
StickerDesignerApp (ctk.CTk)
│
├── LabelConfig         — sheet layout (serialisable)
├── LabelTemplate       — label content design (serialisable)
├── MailMergeData       — Excel/CSV records + navigation
│
├── LayoutEngine        — cm → label positions (stateless)
├── LabelRenderer       — PIL single-label renderer + sheet renderer
│     ├── _barcode_image()   (cached, python-barcode)
│     └── _qr_image()        (cached, qrcode)
│
├── PreviewPanel        — Tk Canvas + PIL image compositing
│     └── toolbar       — zoom / grid / snap / stats
│
├── InputPanel          — CTkScrollableFrame
│     ├── Preset selector
│     ├── Config entries
│     ├── Move pad
│     ├── Template lines (Line 1/2/3)
│     ├── Barcode section
│     ├── QR section
│     ├── Mail merge section
│     └── Export buttons
│
├── ExportEngine        — multi-page PDF + PNG export
└── StatusBar           — library availability display
```

---

## 📄 License
MIT — Free to use and modify.
