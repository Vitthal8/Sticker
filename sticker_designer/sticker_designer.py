import customtkinter as ctk
import tkinter as tk
from tkinter import filedialog, messagebox
from PIL import Image, ImageTk, ImageDraw
import openpyxl  # Replaced Pandas with pure-Python openpyxl
import io
import math

from reportlab.pdfgen import canvas as pdf_canvas
from reportlab.lib.pagesizes import A4
from reportlab.lib.units import cm
from reportlab.graphics.barcode import code128, qr
from reportlab.graphics import renderPDF
from reportlab.graphics.shapes import Drawing

import qrcode
from barcode import Code128
from barcode.writer import ImageWriter

# --- Configuration & Constants ---
ctk.set_appearance_mode("Dark")
ctk.set_default_color_theme("blue")

A4_WIDTH_CM = 21.0
A4_HEIGHT_CM = 29.7
BASE_PX_PER_CM = 40

# Pre-loaded Template Database
TEMPLATE_DATA = [
    {"code": "7128006", "label": "01P", "name": "NJ MPL 01P - 210 x 288 WS", "tm": 0.45, "sm": 0.00, "w": 21.00,
     "h": 28.80, "hg": 0.00, "vg": 0.00},
    {"code": "7128017", "label": "01P", "name": "NJ MPL 01P - 210 x 297 WOD", "tm": 0.00, "sm": 0.00, "w": 21.00,
     "h": 29.70, "hg": 0.00, "vg": 0.00},
    {"code": "7128007", "label": "02L", "name": "NJ MPL 02L - 200 x 146 WR", "tm": 0.25, "sm": 0.50, "w": 20.00,
     "h": 14.60, "hg": 0.00, "vg": 0.00},
    {"code": "7128010", "label": "04P", "name": "NJ MPL 04P - 100 x 145 WR", "tm": 0.35, "sm": 0.30, "w": 10.00,
     "h": 14.50, "hg": 0.30, "vg": 0.00},
    {"code": "7128036", "label": "06L", "name": "NJ MPL 06L - 99 x 93 WR", "tm": 0.40, "sm": 0.40, "w": 9.90, "h": 9.30,
     "hg": 0.40, "vg": 0.40},
    {"code": "7128012", "label": "08L", "name": "NJ MPL 08L - 100 x 72 WR", "tm": 0.45, "sm": 0.35, "w": 10.00,
     "h": 7.20, "hg": 0.30, "vg": 0.00},
    {"code": "7128044", "label": "08LA", "name": "NJ MPL 08LA - 90 x 55 WR", "tm": 1.60, "sm": 0.70, "w": 9.00,
     "h": 5.50, "hg": 1.60, "vg": 1.50},
    {"code": "7128065", "label": "10L", "name": "NJ MPL 10L - 105 x 57 WS", "tm": 0.60, "sm": 0.00, "w": 10.50,
     "h": 5.70, "hg": 0.00, "vg": 0.00},
    {"code": "7128005", "label": "12L", "name": "NJ MPL 12L - 100 x 44 WR", "tm": 0.90, "sm": 0.40, "w": 10.00,
     "h": 4.40, "hg": 0.20, "vg": 0.30},
    {"code": "7128035", "label": "15L", "name": "NJ MPL 15L - 61 x 21 WR", "tm": 3.60, "sm": 1.05, "w": 6.10, "h": 2.10,
     "hg": 0.30, "vg": 3.00},
    {"code": "7128003", "label": "16L", "name": "NJ MPL 16L - 99 x 34 WR", "tm": 1.25, "sm": 0.45, "w": 9.90, "h": 3.40,
     "hg": 0.30, "vg": 0.00},
    {"code": "7128039", "label": "18L", "name": "NJ MPL 18L - 63.5 x 46.6 WR", "tm": 0.87, "sm": 0.68, "w": 6.35,
     "h": 4.66, "hg": 0.30, "vg": 0.00},
    {"code": "7128013", "label": "21L", "name": "NJ MPL 21L - 63.5 x 38 WR", "tm": 1.55, "sm": 0.70, "w": 6.35,
     "h": 3.80, "hg": 0.25, "vg": 0.00},
    {"code": "7128063", "label": "22L", "name": "NJ MPL 22L - 100 x 24 WR", "tm": 0.15, "sm": 0.35, "w": 10.00,
     "h": 2.40, "hg": 0.30, "vg": 0.30},
    {"code": "7128001", "label": "24L", "name": "NJ MPL 24L - 64 x 34 WR", "tm": 1.25, "sm": 0.60, "w": 6.40, "h": 3.40,
     "hg": 0.30, "vg": 0.00},
    {"code": "7128030", "label": "30L", "name": "NJ MPL 30L - 67 x 27.5 WR", "tm": 0.40, "sm": 0.40, "w": 6.70,
     "h": 2.75, "hg": 0.10, "vg": 0.15},
    {"code": "7128022", "label": "30P", "name": "NJ MPL 30P - 39 x 47.5 WR", "tm": 0.25, "sm": 0.45, "w": 3.90,
     "h": 4.75, "hg": 0.15, "vg": 0.15},
    {"code": "7128037", "label": "32P", "name": "NJ MPL 32P - 25 x 70 WR", "tm": 0.55, "sm": 0.50, "w": 2.50, "h": 7.00,
     "hg": 0.00, "vg": 0.20},
    {"code": "7128023", "label": "40L", "name": "NJ MPL 40L - 39 x 35 WR", "tm": 0.30, "sm": 0.45, "w": 3.90, "h": 3.50,
     "hg": 0.15, "vg": 0.15},
    {"code": "7128029", "label": "40P", "name": "NJ MPL 40P - 18 x 73 WR", "tm": 0.25, "sm": 0.60, "w": 1.80, "h": 7.30,
     "hg": 0.20, "vg": 0.00},
    {"code": "7128031", "label": "48L", "name": "NJ MPL 48L - 48 x 24 WR", "tm": 0.50, "sm": 0.45, "w": 4.80, "h": 2.40,
     "hg": 0.30, "vg": 0.00},
    {"code": "7128038", "label": "56L", "name": "NJ MPL 56L - 48 x 20 WR", "tm": 0.20, "sm": 0.60, "w": 4.80, "h": 2.00,
     "hg": 0.20, "vg": 0.10},
    {"code": "7128014", "label": "65L", "name": "NJ MPL 65L - 38 x 21 WR", "tm": 1.20, "sm": 0.50, "w": 3.80, "h": 2.10,
     "hg": 0.20, "vg": 0.00},
    {"code": "7128015", "label": "84L", "name": "NJ MPL 84L - 46 x 11 WR", "tm": 1.80, "sm": 0.55, "w": 4.60, "h": 1.10,
     "hg": 0.50, "vg": 0.15},
    {"code": "7128041", "label": "110L", "name": "NJ MPL 110L - 35 x 10 WR", "tm": 0.70, "sm": 1.15, "w": 3.50,
     "h": 1.00, "hg": 0.30, "vg": 0.30},
]


class StickerDesignerApp(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.title("Sticker Layout Designer Pro - Mail Merge & Barcodes")
        self.geometry("1400x900")

        # --- Data Model ---
        self.excel_data = []  # List of dictionaries for Excel rows
        self.excel_headers = ["None"]
        self.cached_images = {}

        self.params = {
            "top_margin": ctk.DoubleVar(), "side_margin": ctk.DoubleVar(),
            "label_width": ctk.DoubleVar(), "label_height": ctk.DoubleVar(),
            "h_gap": ctk.DoubleVar(), "v_gap": ctk.DoubleVar(),
            "rows": ctk.IntVar(), "cols": ctk.IntVar(),

            # Mapping Parameters
            "map_line_1": ctk.StringVar(value="None"),
            "map_line_2": ctk.StringVar(value="None"),
            "map_code": ctk.StringVar(value="None"),
            "code_type": ctk.StringVar(value="None")
        }

        self.zoom_level = 1.0

        self.grid_columnconfigure(1, weight=1)
        self.grid_rowconfigure(0, weight=1)

        self.create_left_panel()
        self.create_right_panel()

        self.load_template(TEMPLATE_DATA[15]["name"])

    def create_left_panel(self):
        self.left_panel = ctk.CTkScrollableFrame(self, width=400, corner_radius=0)
        self.left_panel.grid(row=0, column=0, sticky="nsew", padx=0, pady=0)

        # 1. Template Selector
        ctk.CTkLabel(self.left_panel, text="1. Select Template", font=("Roboto", 16, "bold")).pack(pady=(15, 5),
                                                                                                   padx=20, anchor="w")
        template_names = [t["name"] for t in TEMPLATE_DATA]
        self.template_combo = ctk.CTkComboBox(self.left_panel, values=template_names, command=self.load_template,
                                              width=300)
        self.template_combo.pack(padx=20, pady=5)

        # Layout Adjustments
        with ctk.CTkExpander(self.left_panel, text="Manual Layout Adjustments") if hasattr(ctk,
                                                                                           'CTkExpander') else ctk.CTkFrame(
                self.left_panel) as frame:
            if not hasattr(ctk, 'CTkExpander'):
                frame.pack(fill="x", padx=10, pady=5)
                ctk.CTkLabel(frame, text="Dimensions (cm)", font=("Roboto", 12, "bold")).pack(anchor="w", padx=5)

            self.create_input_group(frame, [
                ("Top Margin", self.params["top_margin"]), ("Side Margin", self.params["side_margin"]),
                ("Label Width", self.params["label_width"]), ("Label Height", self.params["label_height"]),
                ("Horizontal Gap", self.params["h_gap"]), ("Vertical Gap", self.params["v_gap"]),
            ])

        # 2. Data Source
        ctk.CTkLabel(self.left_panel, text="2. Data Source (Excel)", font=("Roboto", 16, "bold")).pack(pady=(20, 5),
                                                                                                       padx=20,
                                                                                                       anchor="w")
        ctk.CTkButton(self.left_panel, text="Load Excel (.xlsx)", command=self.load_excel, fg_color="#2980b9").pack(
            padx=20, pady=5, fill="x")
        self.lbl_file = ctk.CTkLabel(self.left_panel, text="No file loaded.", text_color="gray")
        self.lbl_file.pack(padx=20, pady=0, anchor="w")

        # 3. Field Mapping
        ctk.CTkLabel(self.left_panel, text="3. Mail Merge Mapping", font=("Roboto", 16, "bold")).pack(pady=(20, 5),
                                                                                                      padx=20,
                                                                                                      anchor="w")

        map_frame = ctk.CTkFrame(self.left_panel)
        map_frame.pack(fill="x", padx=10, pady=5)

        self.create_dropdown_mapping(map_frame, "Text Line 1:", self.params["map_line_1"])
        self.create_dropdown_mapping(map_frame, "Text Line 2:", self.params["map_line_2"])

        # Barcode Options
        ctk.CTkLabel(map_frame, text="Code Options:", font=("Roboto", 12, "bold")).pack(anchor="w", padx=10,
                                                                                        pady=(10, 0))
        code_type_frame = ctk.CTkFrame(map_frame, fg_color="transparent")
        code_type_frame.pack(fill="x", padx=5)

        ctk.CTkRadioButton(code_type_frame, text="None", variable=self.params["code_type"], value="None",
                           command=self.delayed_update).pack(side="left", padx=5)
        ctk.CTkRadioButton(code_type_frame, text="QR Code", variable=self.params["code_type"], value="QR",
                           command=self.delayed_update).pack(side="left", padx=5)
        ctk.CTkRadioButton(code_type_frame, text="Barcode", variable=self.params["code_type"], value="Barcode",
                           command=self.delayed_update).pack(side="left", padx=5)

        self.create_dropdown_mapping(map_frame, "Code Data:", self.params["map_code"])

        # Actions
        ctk.CTkLabel(self.left_panel, text="4. Export", font=("Roboto", 16, "bold")).pack(pady=(20, 5), padx=20,
                                                                                          anchor="w")
        ctk.CTkButton(self.left_panel, text="Generate Merged PDF", command=self.export_merged_pdf, height=40,
                      fg_color="#e67e22", hover_color="#d35400", font=("Roboto", 14, "bold"), text_color="black").pack(
            fill="x", padx=20, pady=10)

    def create_input_group(self, parent, inputs):
        for label_text, variable in inputs:
            row = ctk.CTkFrame(parent, fg_color="transparent")
            row.pack(fill="x", padx=5, pady=2)
            ctk.CTkLabel(row, text=label_text, width=100, anchor="w").pack(side="left")
            entry = ctk.CTkEntry(row, textvariable=variable, width=80)
            entry.pack(side="right")
            entry.bind("<KeyRelease>", lambda e: self.delayed_update())

    def create_dropdown_mapping(self, parent, label_text, variable):
        row = ctk.CTkFrame(parent, fg_color="transparent")
        row.pack(fill="x", padx=5, pady=5)
        ctk.CTkLabel(row, text=label_text, width=80, anchor="w").pack(side="left")
        combo = ctk.CTkComboBox(row, variable=variable, values=self.excel_headers,
                                command=lambda e: self.delayed_update())
        combo.pack(side="right", expand=True, fill="x", padx=(5, 0))
        if not hasattr(self, 'mapping_combos'): self.mapping_combos = []
        self.mapping_combos.append(combo)

    def create_right_panel(self):
        self.right_panel = ctk.CTkFrame(self, fg_color="#2b2b2b")
        self.right_panel.grid(row=0, column=1, sticky="nsew", padx=10, pady=10)

        toolbar = ctk.CTkFrame(self.right_panel, height=40)
        toolbar.pack(fill="x", side="top", padx=5, pady=5)

        ctk.CTkLabel(toolbar, text="Live Preview (First Row of Data)", font=("Roboto", 12, "italic")).pack(side="left",
                                                                                                           padx=10)

        self.zoom_lbl = ctk.CTkLabel(toolbar, text="100%")
        self.zoom_lbl.pack(side="right", padx=10)
        ctk.CTkButton(toolbar, text="-", width=30, command=lambda: self.zoom(-0.1)).pack(side="right", padx=2)
        ctk.CTkButton(toolbar, text="+", width=30, command=lambda: self.zoom(0.1)).pack(side="right", padx=2)

        self.canvas_frame = ctk.CTkFrame(self.right_panel)
        self.canvas_frame.pack(fill="both", expand=True, padx=5, pady=5)
        self.canvas = tk.Canvas(self.canvas_frame, bg="#444", highlightthickness=0)
        self.canvas.pack(fill="both", expand=True)

    # --- Logic ---

    def load_template(self, choice):
        tmpl = next((item for item in TEMPLATE_DATA if item["name"] == choice), None)
        if tmpl:
            self.params["top_margin"].set(tmpl["tm"])
            self.params["side_margin"].set(tmpl["sm"])
            self.params["label_width"].set(tmpl["w"])
            self.params["label_height"].set(tmpl["h"])
            self.params["h_gap"].set(tmpl["hg"])
            self.params["v_gap"].set(tmpl["vg"])
            self.template_combo.set(choice)
            self.recalc_grid_dimensions()
            self.draw_preview()

    def load_excel(self):
        file_path = filedialog.askopenfilename(filetypes=[("Excel Files", "*.xlsx")])
        if file_path:
            try:
                # Use pure python openpyxl instead of pandas
                wb = openpyxl.load_workbook(file_path, data_only=True)
                sheet = wb.active
                rows = list(sheet.iter_rows(values_only=True))

                if len(rows) > 0:
                    # Extract headers (first row)
                    headers = [str(h) if h is not None else f"Col_{i}" for i, h in enumerate(rows[0])]
                    self.excel_headers = ["None"] + headers

                    # Extract data rows into a list of dictionaries
                    self.excel_data = []
                    for row in rows[1:]:
                        row_dict = {}
                        for i, cell in enumerate(row):
                            val = "" if cell is None else str(cell)
                            row_dict[headers[i]] = val
                        self.excel_data.append(row_dict)

                self.lbl_file.configure(text=f"Loaded: {file_path.split('/')[-1]} ({len(self.excel_data)} rows)")

                for combo in self.mapping_combos:
                    combo.configure(values=self.excel_headers)

                self.cached_images.clear()
                self.draw_preview()
            except Exception as e:
                messagebox.showerror("Error", f"Failed to load Excel file:\n{e}")

    def recalc_grid_dimensions(self):
        try:
            avail_w = A4_WIDTH_CM - (2 * self.params["side_margin"].get())
            avail_h = A4_HEIGHT_CM - (2 * self.params["top_margin"].get())

            cols = int((avail_w + self.params["h_gap"].get()) / (
                        self.params["label_width"].get() + self.params["h_gap"].get()))
            rows = int((avail_h + self.params["v_gap"].get()) / (
                        self.params["label_height"].get() + self.params["v_gap"].get()))

            self.params["cols"].set(max(1, cols))
            self.params["rows"].set(max(1, rows))
        except:
            pass

    def delayed_update(self):
        if hasattr(self, '_after_id'): self.after_cancel(self._after_id)
        self._after_id = self.after(300, self.draw_preview)

    def zoom(self, delta):
        self.zoom_level = round(max(0.4, min(3.0, self.zoom_level + delta)), 1)
        self.zoom_lbl.configure(text=f"{int(self.zoom_level * 100)}%")
        self.draw_preview()

    # --- Rendering ---

    def draw_preview(self):
        self.canvas.delete("all")
        scale = BASE_PX_PER_CM * self.zoom_level

        sheet_w, sheet_h = A4_WIDTH_CM * scale, A4_HEIGHT_CM * scale
        c_width, c_height = self.canvas.winfo_width(), self.canvas.winfo_height()
        offset_x = max(20, (c_width - sheet_w) / 2)
        offset_y = max(20, (c_height - sheet_h) / 2)

        self.canvas.create_rectangle(offset_x, offset_y, offset_x + sheet_w, offset_y + sheet_h, fill="white",
                                     outline="#ccc", width=2)

        rows, cols = self.params["rows"].get(), self.params["cols"].get()
        w_px = self.params["label_width"].get() * scale
        h_px = self.params["label_height"].get() * scale

        sample_data = {"l1": "Sample Line 1", "l2": "Sample Line 2", "code": "123456789"}
        if self.excel_data:
            row_data = self.excel_data[0]
            if self.params["map_line_1"].get() != "None": sample_data["l1"] = row_data.get(
                self.params["map_line_1"].get(), "")
            if self.params["map_line_2"].get() != "None": sample_data["l2"] = row_data.get(
                self.params["map_line_2"].get(), "")
            if self.params["map_code"].get() != "None": sample_data["code"] = row_data.get(
                self.params["map_code"].get(), "")

        for r in range(rows):
            for c in range(cols):
                x1 = offset_x + (self.params["side_margin"].get() * scale) + (
                            c * (w_px + (self.params["h_gap"].get() * scale)))
                y1 = offset_y + (self.params["top_margin"].get() * scale) + (
                            r * (h_px + (self.params["v_gap"].get() * scale)))

                self.canvas.create_rectangle(x1, y1, x1 + w_px, y1 + h_px, outline="#999", width=1, dash=(2, 2))
                self.draw_sticker_content_preview(x1, y1, w_px, h_px, sample_data, scale)

        self.canvas.configure(scrollregion=self.canvas.bbox("all"))

    def draw_sticker_content_preview(self, x, y, w, h, data, scale):
        f_size = int(10 * self.zoom_level)
        self.canvas.create_text(x + 5, y + 5, text=data["l1"], anchor="nw", font=("Arial", f_size, "bold"),
                                fill="black")
        self.canvas.create_text(x + 5, y + 5 + f_size + 5, text=data["l2"], anchor="nw", font=("Arial", f_size),
                                fill="#333")

        ctype = self.params["code_type"].get()
        code_data = data["code"]

        if ctype != "None" and code_data:
            code_w_px, code_h_px = min(w * 0.8, h * 0.5), min(w * 0.8, h * 0.5)
            if ctype == "Barcode": code_h_px = h * 0.3

            cx = x + (w / 2)
            cy = y + h - (code_h_px / 2) - 10

            cache_key = f"{ctype}_{code_data}_{self.zoom_level}"
            if cache_key not in self.cached_images:
                try:
                    if ctype == "QR":
                        qr_img = qrcode.make(code_data).resize((int(code_w_px), int(code_h_px)))
                        self.cached_images[cache_key] = ImageTk.PhotoImage(qr_img)
                    elif ctype == "Barcode":
                        rv = io.BytesIO()
                        Code128(code_data, writer=ImageWriter()).write(rv, options={"write_text": False,
                                                                                    "module_width": 0.2,
                                                                                    "module_height": 5.0})
                        b_img = Image.open(rv).resize((int(code_w_px), int(code_h_px)))
                        self.cached_images[cache_key] = ImageTk.PhotoImage(b_img)
                except Exception as e:
                    print("Preview render error:", e)
                    self.canvas.create_rectangle(cx - code_w_px / 2, cy - code_h_px / 2, cx + code_w_px / 2,
                                                 cy + code_h_px / 2, fill="#eee")
                    self.canvas.create_text(cx, cy, text=ctype)
                    return

            if cache_key in self.cached_images:
                self.canvas.create_image(cx, cy, image=self.cached_images[cache_key], anchor="center")

    # --- PDF Export Engine ---

    def export_merged_pdf(self):
        if not self.excel_data:
            messagebox.showwarning("No Data", "Please load an Excel file first.")
            return

        file_path = filedialog.asksaveasfilename(defaultextension=".pdf", filetypes=[("PDF", "*.pdf")])
        if not file_path: return

        c = pdf_canvas.Canvas(file_path, pagesize=A4)

        w, h = self.params["label_width"].get() * cm, self.params["label_height"].get() * cm
        tm, sm = self.params["top_margin"].get() * cm, self.params["side_margin"].get() * cm
        hg, vg = self.params["h_gap"].get() * cm, self.params["v_gap"].get() * cm
        rows, cols = self.params["rows"].get(), self.params["cols"].get()
        page_height = A4[1]

        df_idx = 0
        total_rows = len(self.excel_data)

        col1 = self.params["map_line_1"].get()
        col2 = self.params["map_line_2"].get()
        colcode = self.params["map_code"].get()
        ctype = self.params["code_type"].get()

        while df_idx < total_rows:
            for r in range(rows):
                for col in range(cols):
                    if df_idx >= total_rows: break

                    row_data = self.excel_data[df_idx]

                    x = sm + (col * (w + hg))
                    y = page_height - (tm + (r * (h + vg)) + h)

                    l1_text = row_data.get(col1, "") if col1 != "None" else ""
                    l2_text = row_data.get(col2, "") if col2 != "None" else ""
                    code_text = row_data.get(colcode, "") if colcode != "None" else ""

                    c.setFont("Helvetica-Bold", 10)
                    c.drawString(x + 5, y + h - 15, l1_text)
                    c.setFont("Helvetica", 8)
                    c.drawString(x + 5, y + h - 28, l2_text)

                    if ctype != "None" and code_text:
                        try:
                            if ctype == "QR":
                                qr_code = qr.QrCodeWidget(code_text)
                                bounds = qr_code.getBounds()
                                width = bounds[2] - bounds[0]
                                qr_size = 2.5 * cm
                                scale = qr_size / width

                                d = Drawing(qr_size, qr_size, transform=[scale, 0, 0, scale, 0, 0])
                                d.add(qr_code)
                                renderPDF.draw(d, c, x + (w - qr_size) / 2, y + 5)

                            elif ctype == "Barcode":
                                barcode = code128.Code128(code_text, barHeight=1.0 * cm, barWidth=0.03 * cm)
                                renderPDF.draw(barcode, c, x + (w - barcode.width) / 2, y + 5)
                                c.setFont("Helvetica", 6)
                                c.drawCentredString(x + w / 2, y - 3, code_text)

                        except Exception as e:
                            print(f"Error drawing code for row {df_idx}: {e}")

                    df_idx += 1
            c.showPage()

        c.save()
        messagebox.showinfo("Success",
                            f"Mail Merge complete! Generated {math.ceil(total_rows / (rows * cols))} pages.\nSaved to {file_path}")


if __name__ == "__main__":
    app = StickerDesignerApp()
    app.mainloop()