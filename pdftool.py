"""
PDF Toolkit - 6 essential PDF tools
Requirements: pip install pypdf reportlab python-docx openpyxl
"""

import os
import threading
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, simpledialog
from pathlib import Path

try:
    from pypdf import PdfReader, PdfWriter
    PYPDF_OK = True
except ImportError:
    PYPDF_OK = False

try:
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.units import inch
    from reportlab.lib import colors as rlc
    from reportlab.pdfgen import canvas as rl_canvas
    from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle
    from reportlab.lib.styles import getSampleStyleSheet
    REPORTLAB_OK = True
except ImportError:
    REPORTLAB_OK = False

try:
    from docx import Document as DocxDocument
    DOCX_OK = True
except ImportError:
    DOCX_OK = False

try:
    import openpyxl
    OPENPYXL_OK = True
except ImportError:
    OPENPYXL_OK = False

# ── Colours ───────────────────────────────────────────────────────────────────
BG      = "#1e1e2e"
PANEL   = "#181825"
CARD    = "#313244"
ACCENT  = "#cba6f7"
BLUE    = "#89b4fa"
GREEN   = "#a6e3a1"
YELLOW  = "#f9e2af"
RED     = "#f38ba8"
TEXT    = "#cdd6f4"
SUBTEXT = "#a6adc8"
BTN     = "#45475a"
HOVER   = "#585b70"

TOOLS = [
    ("Merge PDF",    "Combine multiple PDFs into one file",   "#89b4fa", "⊕"),
    ("Split PDF",    "Split a PDF into individual pages",     "#a6e3a1", "✂"),
    ("PDF to Word",  "Extract PDF text into a Word document", "#f9e2af", "W"),
    ("PDF to Excel", "Extract PDF tables into a spreadsheet", "#cba6f7", "X"),
    ("Word to PDF",  "Convert a Word document to PDF",        "#f38ba8", "W"),
    ("Excel to PDF", "Convert a spreadsheet to PDF",          "#89dceb", "X"),
]


# ═══════════════════════════════════════════════════════════════════════════════
# Helpers
# ═══════════════════════════════════════════════════════════════════════════════

def ask_open(title, filetypes, multiple=False):
    if multiple:
        return list(filedialog.askopenfilenames(title=title, filetypes=filetypes))
    return filedialog.askopenfilename(title=title, filetypes=filetypes)

def ask_save(title, filetypes):
    ext = filetypes[0][1].lstrip("*")
    return filedialog.asksaveasfilename(title=title, filetypes=filetypes,
                                        defaultextension=ext)

def ok(msg):  messagebox.showinfo("✅ Done", msg)
def err(msg): messagebox.showerror("❌ Error", msg)

def need(*pairs):
    missing = [name for flag, name in pairs if not flag]
    if missing:
        err(f"Install missing library first:\n\npip install {' '.join(missing)}")
        return False
    return True


# ═══════════════════════════════════════════════════════════════════════════════
# Tool Logic
# ═══════════════════════════════════════════════════════════════════════════════

def run_merge():
    if not need((PYPDF_OK, "pypdf")): return
    files = ask_open("Select PDFs to Merge",
                     filetypes=[("PDF files", "*.pdf")], multiple=True)
    if not files: return
    out = ask_save("Save Merged PDF", [("PDF files", "*.pdf")])
    if not out: return
    try:
        writer = PdfWriter()
        for f in files:
            reader = PdfReader(f)
            for page in reader.pages:
                writer.add_page(page)
        with open(out, "wb") as fp:
            writer.write(fp)
        ok(f"Merged {len(files)} PDFs successfully!\n\nSaved to:\n{out}")
    except Exception as e:
        err(str(e))


def run_split():
    if not need((PYPDF_OK, "pypdf")): return
    f = ask_open("Select PDF to Split", [("PDF files", "*.pdf")])
    if not f: return
    folder = filedialog.askdirectory(title="Select Output Folder")
    if not folder: return
    try:
        reader = PdfReader(f)
        base = Path(f).stem
        total = len(reader.pages)
        for i, page in enumerate(reader.pages):
            writer = PdfWriter()
            writer.add_page(page)
            out = os.path.join(folder, f"{base}_page{i+1}.pdf")
            with open(out, "wb") as fp:
                writer.write(fp)
        ok(f"Split into {total} pages!\n\nSaved to:\n{folder}")
    except Exception as e:
        err(str(e))


def run_pdf_to_word():
    if not need((DOCX_OK, "python-docx")): return
    try:
        import pdfplumber
    except ImportError:
        err("Install pdfplumber:\n\npip install pdfplumber")
        return
    f = ask_open("Select PDF", [("PDF files", "*.pdf")])
    if not f: return
    out = ask_save("Save Word Document", [("Word files", "*.docx")])
    if not out: return
    try:
        import pdfplumber
        from docx.shared import Pt, RGBColor
        from docx.enum.text import WD_ALIGN_PARAGRAPH
        from docx.oxml.ns import qn
        from docx.oxml import OxmlElement

        def set_cell_bg(cell, hex_color):
            tc   = cell._tc
            tcPr = tc.get_or_add_tcPr()
            shd  = OxmlElement("w:shd")
            shd.set(qn("w:val"),   "clear")
            shd.set(qn("w:color"), "auto")
            shd.set(qn("w:fill"),  hex_color)
            tcPr.append(shd)

        def guess_style(line_text, font_size):
            if font_size and font_size >= 16 and len(line_text) < 80:
                return "Heading 1"
            if font_size and font_size >= 13 and len(line_text) < 80:
                return "Heading 2"
            return "Normal"

        doc = DocxDocument()
        title = doc.add_heading(Path(f).stem, level=0)
        title.alignment = WD_ALIGN_PARAGRAPH.CENTER

        with pdfplumber.open(f) as pdf:
            for page_num, page in enumerate(pdf.pages, start=1):
                ph = doc.add_heading(f"Page {page_num}", level=1)
                ph.runs[0].font.color.rgb = RGBColor(0x89, 0xB4, 0xFA)

                tables       = page.extract_tables()
                table_bboxes = [t.bbox for t in page.find_tables()]

                # Non-table text
                if table_bboxes:
                    try:
                        filtered = page.filter(
                            lambda obj, bboxes=table_bboxes: not any(
                                obj.get("x0", 0) >= bb[0] and
                                obj.get("x1", 0) <= bb[2] and
                                obj.get("top", 0) >= bb[1] and
                                obj.get("bottom", 0) <= bb[3]
                                for bb in bboxes
                            )
                        )
                        words   = filtered.extract_words(extra_attrs=["size", "fontname"])
                        nt_text = filtered.extract_text() or ""
                    except Exception:
                        words   = []
                        nt_text = ""
                else:
                    words   = page.extract_words(extra_attrs=["size", "fontname"])
                    nt_text = page.extract_text() or ""

                if words:
                    lines_dict = {}
                    for w in words:
                        key = round(w.get("top", 0) / 4) * 4
                        lines_dict.setdefault(key, []).append(w)

                    for key in sorted(lines_dict):
                        line_words = sorted(lines_dict[key], key=lambda w: w["x0"])
                        line_text  = " ".join(w["text"] for w in line_words).strip()
                        if not line_text:
                            continue
                        avg_size = sum(w.get("size", 11) for w in line_words) / len(line_words)
                        style    = guess_style(line_text, avg_size)
                        p        = doc.add_paragraph(style=style)
                        run      = p.add_run(line_text)
                        if style == "Normal":
                            run.font.size = Pt(round(avg_size))
                        if any("Bold" in w.get("fontname", "") for w in line_words):
                            run.bold = True
                elif nt_text.strip():
                    for line in nt_text.splitlines():
                        line = line.strip()
                        if line:
                            doc.add_paragraph(line)

                # Tables
                for t_idx, table_data in enumerate(tables):
                    if not table_data:
                        continue
                    rows = len(table_data)
                    cols = max(len(r) for r in table_data)
                    tbl  = doc.add_table(rows=rows, cols=cols)
                    tbl.style = "Table Grid"

                    for r_idx, row in enumerate(table_data):
                        for c_idx, val in enumerate(row):
                            if c_idx >= cols:
                                break
                            cell      = tbl.cell(r_idx, c_idx)
                            cell.text = val if val is not None else ""
                            runs      = cell.paragraphs[0].runs
                            if runs:
                                runs[0].font.size = Pt(10)
                            if r_idx == 0:
                                set_cell_bg(cell, "313244")
                                p = cell.paragraphs[0]
                                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                                for r in p.runs:
                                    r.bold           = True
                                    r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
                            elif r_idx % 2 == 0:
                                set_cell_bg(cell, "F0F0F0")

                    doc.add_paragraph()

        doc.save(out)
        ok(f"PDF converted to Word!\n\nSaved to:\n{out}")
    except Exception as e:
        err(str(e))

def run_pdf_to_excel():
    try:
        import pdfplumber
        PDFPLUMBER_OK = True
    except ImportError:
        PDFPLUMBER_OK = False

    if not need((OPENPYXL_OK, "openpyxl"), (PDFPLUMBER_OK, "pdfplumber")): return
    files = ask_open("Select PDF(s)", [("PDF files", "*.pdf")], multiple=True)
    if not files: return
    out = ask_save("Save Excel File", [("Excel files", "*.xlsx")])
    if not out: return

    try:
        import pdfplumber
        from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
        from openpyxl.utils import get_column_letter

        header_font  = Font(bold=True, color="FFFFFF")
        header_fill  = PatternFill("solid", fgColor="313244")
        alt_fill     = PatternFill("solid", fgColor="F0F0F0")
        border_side  = Side(style="thin", color="AAAAAA")
        cell_border  = Border(left=border_side, right=border_side,
                              top=border_side,  bottom=border_side)
        center_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
        left_align   = Alignment(horizontal="left",   vertical="center", wrap_text=True)

        def autofit(ws):
            for col in ws.columns:
                max_len = 0
                col_letter = get_column_letter(col[0].column)
                for cell in col:
                    try:
                        val_len = len(str(cell.value)) if cell.value else 0
                        max_len = max(max_len, val_len)
                    except Exception:
                        pass
                ws.column_dimensions[col_letter].width = min(max_len + 4, 50)

        def fill_sheet(ws, pdf_path):
            current_row = 1
            with pdfplumber.open(pdf_path) as pdf:
                for page_num, page in enumerate(pdf.pages, start=1):
                    tables = page.extract_tables()

                    # Extract non-table text by filtering out table bounding boxes
                    table_bboxes = [t.bbox for t in page.find_tables()]
                    if table_bboxes:
                        try:
                            filtered = page.filter(
                                lambda obj, bboxes=table_bboxes: not any(
                                    obj.get("x0", 0) >= bb[0] and
                                    obj.get("x1", 0) <= bb[2] and
                                    obj.get("top", 0) >= bb[1] and
                                    obj.get("bottom", 0) <= bb[3]
                                    for bb in bboxes
                                )
                            )
                            non_table_text = filtered.extract_text() or ""
                        except Exception:
                            non_table_text = ""
                    else:
                        non_table_text = page.extract_text() or ""

                    # Write non-table text first
                    nt_lines = [l.strip() for l in non_table_text.splitlines() if l.strip()]
                    if nt_lines:
                        lbl = ws.cell(row=current_row, column=1,
                                      value=f"Page {page_num}  —  Text")
                        lbl.font = Font(bold=True, size=11, color="89B4FA")
                        current_row += 1
                        for line in nt_lines:
                            ws.cell(row=current_row, column=1,
                                    value=line).alignment = left_align
                            current_row += 1
                        current_row += 1

                    # Write tables
                    if tables:
                        for t_idx, table in enumerate(tables):
                            if not table:
                                continue
                            lbl = ws.cell(row=current_row, column=1,
                                          value=f"Page {page_num}  —  Table {t_idx + 1}")
                            lbl.font = Font(bold=True, size=11, color="CBA6F7")
                            current_row += 1
                            for r_idx, row in enumerate(table):
                                for c_idx, val in enumerate(row, start=1):
                                    cell = ws.cell(row=current_row, column=c_idx,
                                                   value=val if val is not None else "")
                                    cell.border = cell_border
                                    if r_idx == 0:
                                        cell.font      = header_font
                                        cell.fill      = header_fill
                                        cell.alignment = center_align
                                    else:
                                        cell.alignment = left_align
                                        if r_idx % 2 == 0:
                                            cell.fill = alt_fill
                                current_row += 1
                            current_row += 1

        wb = openpyxl.Workbook()
        wb.remove(wb.active)

        for pdf_path in files:
            stem = Path(pdf_path).stem[:31]
            existing = wb.sheetnames
            sheet_name = stem
            counter = 1
            while sheet_name in existing:
                suffix = f" ({counter})"
                sheet_name = stem[:31 - len(suffix)] + suffix
                counter += 1
            ws = wb.create_sheet(title=sheet_name)
            fill_sheet(ws, pdf_path)
            autofit(ws)

        wb.save(out)
        count = len(files)
        ok(f"Converted {count} PDF{'s' if count > 1 else ''} to Excel!\n"
           f"Each PDF is a separate sheet.\n\nSaved to:\n{out}")
    except Exception as e:
        err(str(e))

def run_word_to_pdf():
    if not need((DOCX_OK, "python-docx"), (REPORTLAB_OK, "reportlab")): return
    f = ask_open("Select Word Document", [("Word files", "*.docx")])
    if not f: return
    out = ask_save("Save PDF", [("PDF files", "*.pdf")])
    if not out: return
    try:
        doc = DocxDocument(f)
        pdfdoc = SimpleDocTemplate(out, pagesize=A4,
                                   leftMargin=inch, rightMargin=inch,
                                   topMargin=inch, bottomMargin=inch)
        styles = getSampleStyleSheet()
        story = []

        heading_map = {
            "Heading 1": styles["Heading1"],
            "Heading 2": styles["Heading2"],
            "Heading 3": styles["Heading3"],
            "Title":     styles["Title"],
        }

        for para in doc.paragraphs:
            text = para.text.strip()
            if not text:
                story.append(Spacer(1, 6))
                continue
            safe = (text.replace("&", "&amp;")
                        .replace("<", "&lt;")
                        .replace(">", "&gt;"))
            style = heading_map.get(para.style.name, styles["Normal"])
            try:
                story.append(Paragraph(safe, style))
            except Exception:
                story.append(Paragraph(safe, styles["Normal"]))
            story.append(Spacer(1, 4))

        pdfdoc.build(story)
        ok(f"Word converted to PDF!\n\nSaved to:\n{out}")
    except Exception as e:
        err(str(e))


def run_excel_to_pdf():
    if not need((OPENPYXL_OK, "openpyxl"), (REPORTLAB_OK, "reportlab")): return
    f = ask_open("Select Excel File", [("Excel files", "*.xlsx *.xls")])
    if not f: return
    out = ask_save("Save PDF", [("PDF files", "*.pdf")])
    if not out: return
    try:
        wb = openpyxl.load_workbook(f, data_only=True)
        styles = getSampleStyleSheet()
        pdfdoc = SimpleDocTemplate(out, pagesize=A4,
                                   leftMargin=0.5*inch, rightMargin=0.5*inch,
                                   topMargin=0.75*inch, bottomMargin=0.75*inch)
        story = []

        for sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            story.append(Paragraph(f"Sheet: {sheet_name}", styles["Heading1"]))
            story.append(Spacer(1, 8))

            data = []
            for row in ws.iter_rows(values_only=True):
                row_data = [str(c) if c is not None else "" for c in row]
                if any(c.strip() for c in row_data):
                    data.append(row_data)

            if data:
                # Auto-fit columns
                col_count = max(len(r) for r in data)
                col_width = (A4[0] - inch) / col_count

                table = Table(data, colWidths=[col_width] * col_count,
                              repeatRows=1)
                table.setStyle(TableStyle([
                    ("BACKGROUND",  (0, 0), (-1, 0),  rlc.HexColor("#313244")),
                    ("TEXTCOLOR",   (0, 0), (-1, 0),  rlc.white),
                    ("FONTNAME",    (0, 0), (-1, 0),  "Helvetica-Bold"),
                    ("FONTSIZE",    (0, 0), (-1, -1), 8),
                    ("BACKGROUND",  (0, 1), (-1, -1), rlc.HexColor("#f5f5f5")),
                    ("ROWBACKGROUNDS", (0, 1), (-1, -1),
                     [rlc.white, rlc.HexColor("#f0f0f0")]),
                    ("GRID",        (0, 0), (-1, -1), 0.4, rlc.grey),
                    ("ALIGN",       (0, 0), (-1, -1), "LEFT"),
                    ("VALIGN",      (0, 0), (-1, -1), "MIDDLE"),
                    ("PADDING",     (0, 0), (-1, -1), 4),
                ]))
                story.append(table)
            else:
                story.append(Paragraph("(Empty sheet)", styles["Normal"]))

            story.append(Spacer(1, 20))

        pdfdoc.build(story)
        ok(f"Excel converted to PDF!\n\nSaved to:\n{out}")
    except Exception as e:
        err(str(e))


TOOL_FN = {
    "Merge PDF":    run_merge,
    "Split PDF":    run_split,
    "PDF to Word":  run_pdf_to_word,
    "PDF to Excel": run_pdf_to_excel,
    "Word to PDF":  run_word_to_pdf,
    "Excel to PDF": run_excel_to_pdf,
}


# ═══════════════════════════════════════════════════════════════════════════════
# UI
# ═══════════════════════════════════════════════════════════════════════════════

class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("PDF Toolkit")
        self.geometry("780x540")
        self.resizable(False, False)
        self.configure(bg=BG)
        self._build()

    def _build(self):
        # ── Header ──────────────────────────────────────────────────────────
        header = tk.Frame(self, bg=PANEL, height=72)
        header.pack(fill="x")
        header.pack_propagate(False)

        tk.Label(header, text="📄  PDF Toolkit",
                 bg=PANEL, fg=ACCENT,
                 font=("Segoe UI", 20, "bold")).pack(side="left", padx=24, pady=18)

        tk.Label(header, text="6 essential PDF tools — fast & offline",
                 bg=PANEL, fg=SUBTEXT,
                 font=("Segoe UI", 10)).pack(side="left")

        # ── Cards grid ──────────────────────────────────────────────────────
        grid = tk.Frame(self, bg=BG)
        grid.pack(fill="both", expand=True, padx=24, pady=24)

        for idx, (name, desc, color, icon) in enumerate(TOOLS):
            row, col = divmod(idx, 3)
            card = self._make_card(grid, name, desc, color, icon)
            card.grid(row=row, column=col, padx=10, pady=10, sticky="nsew")

        for c in range(3):
            grid.columnconfigure(c, weight=1)
        for r in range(2):
            grid.rowconfigure(r, weight=1)

        # ── Status bar ──────────────────────────────────────────────────────
        self._status = tk.StringVar(value="Ready  ·  Click any tool to begin")
        bar = tk.Frame(self, bg=PANEL, height=32)
        bar.pack(fill="x", side="bottom")
        bar.pack_propagate(False)
        tk.Label(bar, textvariable=self._status,
                 bg=PANEL, fg=SUBTEXT,
                 font=("Segoe UI", 9), anchor="w").pack(side="left", padx=16, pady=6)
        tk.Label(bar, text="developed by sudipshrestha",
                 bg=PANEL, fg=ACCENT,
                 font=("Segoe UI", 9, "italic"), anchor="e").pack(side="right", padx=16, pady=6)

    # ── Card widget ─────────────────────────────────────────────────────────
    def _make_card(self, parent, name, desc, color, icon):
        card = tk.Frame(parent, bg=CARD, cursor="hand2")

        # coloured top bar
        tk.Frame(card, bg=color, height=5).pack(fill="x")

        body = tk.Frame(card, bg=CARD)
        body.pack(fill="both", expand=True, padx=16, pady=14)

        # icon + title row
        top = tk.Frame(body, bg=CARD)
        top.pack(fill="x")
        tk.Label(top, text=icon, bg=CARD, fg=color,
                 font=("Segoe UI", 28, "bold")).pack(side="left")
        tk.Label(top, text=name, bg=CARD, fg=TEXT,
                 font=("Segoe UI", 12, "bold"), anchor="w",
                 wraplength=140).pack(side="left", padx=10)

        # description
        tk.Label(body, text=desc, bg=CARD, fg=SUBTEXT,
                 font=("Segoe UI", 9), anchor="w",
                 wraplength=190, justify="left").pack(anchor="w", pady=(8, 0))

        # run button
        btn = tk.Frame(body, bg=color)
        btn.pack(anchor="w", pady=(14, 0))
        btn_lbl = tk.Label(btn, text="  Run  ", bg=color, fg=BG,
                           font=("Segoe UI", 9, "bold"),
                           padx=6, pady=4, cursor="hand2")
        btn_lbl.pack()

        # click handler
        def on_click(e=None, n=name):
            self._status.set(f"Running: {n} …")
            self.update_idletasks()
            fn = TOOL_FN[n]
            threading.Thread(target=self._run, args=(fn, n), daemon=True).start()

        # hover effects
        def enter(e):
            card.config(bg=HOVER)
            body.config(bg=HOVER)
            top.config(bg=HOVER)
            for w in body.winfo_children():
                try: w.config(bg=HOVER)
                except: pass

        def leave(e):
            card.config(bg=CARD)
            body.config(bg=CARD)
            top.config(bg=CARD)
            for w in body.winfo_children():
                try: w.config(bg=CARD)
                except: pass
            btn.config(bg=color)
            btn_lbl.config(bg=color)

        for widget in (card, body, top, btn, btn_lbl):
            widget.bind("<Button-1>", on_click)
        for widget in (card, body, top):
            widget.bind("<Enter>", enter)
            widget.bind("<Leave>", leave)

        return card

    def _run(self, fn, name):
        try:
            fn()
            self.after(0, lambda: self._status.set(f"✅  {name} — done"))
        except Exception as e:
            self.after(0, lambda: (messagebox.showerror("Error", str(e)),
                                   self._status.set(f"❌  {name} — failed")))


if __name__ == "__main__":
    App().mainloop()
