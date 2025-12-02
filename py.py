import os
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import threading

# Document processing libs
try:
    import pdfplumber
except Exception:
    pdfplumber = None

try:
    from PyPDF2 import PdfMerger
except Exception:
    PdfMerger = None

try:
    import docx
    from docx import Document
except Exception:
    docx = None
    Document = None

try:
    from docx2pdf import convert as docx2pdf_convert
except Exception:
    docx2pdf_convert = None

# OCR / image libs (optional)
try:
    import pytesseract
except Exception:
    pytesseract = None

try:
    from pdf2image import convert_from_path
except Exception:
    convert_from_path = None

from PIL import Image


# ---------------- Utility functions ----------------

def extract_text_from_pdf(path, use_ocr_if_needed=True):
    """
    Extract text from PDF. First try pdfplumber; if no text and OCR enabled, try OCR.
    Returns extracted text (string).
    """
    if not os.path.exists(path):
        return ""

    text = ""
    if pdfplumber:
        try:
            with pdfplumber.open(path) as pdf:
                for page in pdf.pages:
                    page_text = page.extract_text()
                    if page_text:
                        text += page_text + "\n"
        except Exception as e:
            print("pdfplumber error:", e)

    # If text is empty and OCR is allowed, attempt OCR
    if (not text.strip()) and use_ocr_if_needed and pytesseract and convert_from_path:
        try:
            images = convert_from_path(path)
            for im in images:
                page_text = pytesseract.image_to_string(im)
                text += page_text + "\n"
        except Exception as e:
            print("OCR error or pdf2image/poppler missing:", e)

    return text


def extract_text_from_docx(path):
    """
    Extract paragraphs and simple table text from DOCX.
    """
    if not os.path.exists(path):
        return ""
    if not Document:
        return ""
    doc = Document(path)
    parts = []
    for para in doc.paragraphs:
        if para.text.strip():
            parts.append(para.text)
    # simple table extraction
    for table in doc.tables:
        for row in table.rows:
            row_text = " | ".join([cell.text.strip() for cell in row.cells])
            if row_text.strip():
                parts.append(row_text)
    return "\n".join(parts)


def save_text_to_docx(text, output_path):
    doc = Document()
    for line in text.splitlines():
        doc.add_paragraph(line)
    doc.save(output_path)


def merge_pdfs(paths, output_path):
    if not PdfMerger:
        raise RuntimeError("PyPDF2 (PdfMerger) not installed.")
    merger = PdfMerger()
    for p in paths:
        merger.append(p)
    merger.write(output_path)
    merger.close()


def merge_docx(paths, output_path):
    """
    Simple merge: append paragraphs from each doc into new document.
    Note: formatting and complex objects may be lost/changed.
    """
    if not Document:
        raise RuntimeError("python-docx not installed.")
    new_doc = Document()
    first = True
    for p in paths:
        doc = Document(p)
        if not first:
            new_doc.add_page_break()
        first = False
        for para in doc.paragraphs:
            new_doc.add_paragraph(para.text)
        # append simple table text as paragraph
        for table in doc.tables:
            for row in table.rows:
                row_text = " | ".join([cell.text for cell in row.cells])
                new_doc.add_paragraph(row_text)
    new_doc.save(output_path)


def convert_docx_to_pdf(input_path, output_path=None):
    if not docx2pdf_convert:
        raise RuntimeError("docx2pdf is not installed or not available on this platform.")
    if output_path:
        # docx2pdf API doesn't support specifying output path via function; workaround: change cwd
        # Save into temporary dir then move
        temp_dir = os.path.dirname(output_path)
        docx2pdf_convert(input_path, temp_dir)
        # The produced pdf will have same filename with .pdf inside temp_dir
        base = os.path.splitext(os.path.basename(input_path))[0]
        produced = os.path.join(temp_dir, base + ".pdf")
        if produced != output_path:
            try:
                os.replace(produced, output_path)
            except Exception:
                pass
    else:
        docx2pdf_convert(input_path)

class DocumentProcessorApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Document Processor — PDF & DOCX ")
        self.geometry("900x650")

        self.selected_files = []  # list of (path, type) type: 'pdf' or 'docx'

        self._build_ui()

    def _build_ui(self):
        frm_left = ttk.Frame(self, padding=8)
        frm_right = ttk.Frame(self, padding=8)
        frm_left.pack(side=tk.LEFT, fill=tk.Y)
        frm_right.pack(side=tk.RIGHT, expand=True, fill=tk.BOTH)

        # Left: file controls
        ttk.Label(frm_left, text="Selected files:").pack(anchor=tk.W)
        self.lb_files = tk.Listbox(frm_left, width=45, height=20)
        self.lb_files.pack(pady=6)

        btn_frame = ttk.Frame(frm_left)
        btn_frame.pack(fill=tk.X, pady=6)
        ttk.Button(btn_frame, text="Add Files", command=self.add_files).pack(side=tk.LEFT, padx=2)
        ttk.Button(btn_frame, text="Remove Selected", command=self.remove_selected).pack(side=tk.LEFT, padx=2)
        ttk.Button(btn_frame, text="Clear All", command=self.clear_all).pack(side=tk.LEFT, padx=2)

        # Left: Actions
        ttk.Label(frm_left, text="Actions:").pack(anchor=tk.W, pady=(10, 0))
        ttk.Button(frm_left, text="Extract Text (Selected)", command=self.extract_selected_text).pack(fill=tk.X, pady=2)
        ttk.Button(frm_left, text="Merge PDFs (selected PDFs)", command=self.merge_selected_pdfs).pack(fill=tk.X,
                                                                                                       pady=2)
        ttk.Button(frm_left, text="Merge DOCX (selected DOCX)", command=self.merge_selected_docx).pack(fill=tk.X,
                                                                                                       pady=2)
        ttk.Button(frm_left, text="DOCX → PDF (selected DOCX)", command=self.convert_selected_docx_to_pdf).pack(
            fill=tk.X, pady=2)
        ttk.Button(frm_left, text="Save text to DOCX", command=self.save_text_from_view).pack(fill=tk.X, pady=2)
        ttk.Label(frm_left, text="AbuZarDev").pack(anchor=tk.W, pady=(10, 0))
        # Right: output text area
        ttk.Label(frm_right, text="Output / Extracted Text:").pack(anchor=tk.W)
        self.txt_out = tk.Text(frm_right, wrap=tk.WORD)
        self.txt_out.pack(expand=True, fill=tk.BOTH, pady=6)

        # Bottom status
        self.status = ttk.Label(self, text="Ready", relief=tk.SUNKEN, anchor=tk.W)
        self.status.pack(side=tk.BOTTOM, fill=tk.X)

    # File list management
    def add_files(self):
        paths = filedialog.askopenfilenames(title="Select PDF or DOCX files",
                                            filetypes=[("PDF and DOCX", "*.pdf *.docx"), ("All files", "*.*")])
        for p in paths:
            ext = os.path.splitext(p)[1].lower()
            if ext == ".pdf":
                ftype = "pdf"
            elif ext == ".docx":
                ftype = "docx"
            else:
                continue
            self.selected_files.append((p, ftype))
            self.lb_files.insert(tk.END, f"{os.path.basename(p)}  [{ftype}]")
        self.update_status(f"Added {len(paths)} file(s).")

    def remove_selected(self):
        sel = list(self.lb_files.curselection())
        if not sel:
            return
        for i in reversed(sel):
            self.lb_files.delete(i)
            del self.selected_files[i]
        self.update_status("Removed selected.")

    def clear_all(self):
        self.lb_files.delete(0, tk.END)
        self.selected_files.clear()
        self.update_status("Cleared file list.")

    # Actions
    def extract_selected_text(self):
        sel = self.lb_files.curselection()
        if not sel:
            messagebox.showinfo("Info", "Iltimos, bir yoki bir nechta fayl tanlang.")
            return
        # For simplicity, extract from first selected file and show
        idx = sel[0]
        path, ftype = self.selected_files[idx]
        self.update_status(f"Extracting text from {os.path.basename(path)} ...")
        self.txt_out.delete("1.0", tk.END)

        def job():
            try:
                if ftype == "pdf":
                    txt = extract_text_from_pdf(path, use_ocr_if_needed=True)
                else:
                    txt = extract_text_from_docx(path)
                if not txt.strip():
                    txt = "[Hujjatdan matn topilmadi yoki OCR moslamalari o'rnatilmagan]"
                self.txt_out.insert(tk.END, txt)
                self.update_status("Extraction complete.")
            except Exception as e:
                self.update_status(f"Error: {e}")
                messagebox.showerror("Xato", str(e))

        threading.Thread(target=job, daemon=True).start()

    def merge_selected_pdfs(self):
        paths = [p for p, t in self.selected_files if t == "pdf"]
        if len(paths) < 2:
            messagebox.showinfo("Info", "Iltimos, kamida 2 ta PDF tanlang (yoki listga qo'shing).")
            return
        out = filedialog.asksaveasfilename(defaultextension=".pdf", filetypes=[("PDF", "*.pdf")],
                                           title="Save merged PDF as")
        if not out:
            return
        self.update_status("Merging PDFs...")

        def job():
            try:
                merge_pdfs(paths, out)
                self.update_status(f"Merged PDFs saved: {out}")
                messagebox.showinfo("OK", f"Birlashtirilgan PDF saqlandi:\n{out}")
            except Exception as e:
                self.update_status(f"Error: {e}")
                messagebox.showerror("Xato", str(e))

        threading.Thread(target=job, daemon=True).start()

    def merge_selected_docx(self):
        paths = [p for p, t in self.selected_files if t == "docx"]
        if len(paths) < 2:
            messagebox.showinfo("Info", "Iltimos, kamida 2 ta DOCX tanlang.")
            return
        out = filedialog.asksaveasfilename(defaultextension=".docx", filetypes=[("Word", "*.docx")],
                                           title="Save merged DOCX as")
        if not out:
            return
        self.update_status("Merging DOCX files...")

        def job():
            try:
                merge_docx(paths, out)
                self.update_status(f"Merged DOCX saved: {out}")
                messagebox.showinfo("OK", f"Birlashtirilgan DOCX saqlandi:\n{out}")
            except Exception as e:
                self.update_status(f"Error: {e}")
                messagebox.showerror("Xato", str(e))

        threading.Thread(target=job, daemon=True).start()

    def convert_selected_docx_to_pdf(self):
        sel = self.lb_files.curselection()
        if not sel:
            messagebox.showinfo("Info", "Iltimos DOCX fayl tanlang.")
            return
        idx = sel[0]
        path, ftype = self.selected_files[idx]
        if ftype != "docx":
            messagebox.showinfo("Info", "Tanlangan fayl DOCX bo'lishi kerak.")
            return
        out = filedialog.asksaveasfilename(defaultextension=".pdf", filetypes=[("PDF", "*.pdf")], title="Save PDF as")
        if not out:
            return
        self.update_status("Converting DOCX to PDF...")

        def job():
            try:
                convert_docx_to_pdf(path, out)
                self.update_status(f"Conversion complete: {out}")
                messagebox.showinfo("OK", f"PDF saqlandi:\n{out}")
            except Exception as e:
                self.update_status(f"Error: {e}")
                messagebox.showerror("Xato", str(e))

        threading.Thread(target=job, daemon=True).start()

    def save_text_from_view(self):
        txt = self.txt_out.get("1.0", tk.END).strip()
        if not txt:
            messagebox.showinfo("Info", "Saqlash uchun matn yo'q.")
            return
        out = filedialog.asksaveasfilename(defaultextension=".docx", filetypes=[("Word", "*.docx"), ("Text", "*.txt")],
                                           title="Save extracted text as")
        if not out:
            return
        self.update_status("Saving...")

        def job():
            try:
                if out.lower().endswith(".docx"):
                    save_text_to_docx(txt, out)
                else:
                    with open(out, "w", encoding="utf-8") as f:
                        f.write(txt)
                self.update_status(f"Saved: {out}")
                messagebox.showinfo("OK", f"Saqlandi:\n{out}")
            except Exception as e:
                self.update_status(f"Error: {e}")
                messagebox.showerror("Xato", str(e))

        threading.Thread(target=job, daemon=True).start()

    def update_status(self, msg):
        self.status.config(text=msg)
if __name__ == "__main__":
    app = DocumentProcessorApp()
    app.mainloop()
