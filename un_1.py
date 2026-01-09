import os
import re
import io
import queue
import threading
from tkinter import filedialog, messagebox, Tk, Text, StringVar, IntVar, BooleanVar
import ttkbootstrap as tb
from ttkbootstrap import Style
import fitz  # PyMuPDF
from PIL import Image
import pytesseract
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import PatternFill


# ============================================================
#                      CONFIGURATION
# ============================================================
class Config:
    EXCEL_COLUMNS = ["Searching Tag", "Findings", "Reference", "Searching Document", "Result"]
    CONTEXT_WORDS_DEFAULT = 3
    HIGHLIGHT_COLOR = "red"
    OCR_DPI = 200
    OCR_THRESHOLD = 8
    OCR_LANG_DEFAULT = "eng"


# ============================================================
#                 PDF EXTRACTION ENGINE
# ============================================================
class PDFExtractor:
    def __init__(self, ocr_lang=None):
        self.ocr_lang = ocr_lang or Config.OCR_LANG_DEFAULT

    def extract_text(self, pdf_path):
        doc = fitz.open(pdf_path)
        full_text_list = []
        pages_lines = []

        for pno in range(len(doc)):
            page = doc.load_page(pno)
            text = page.get_text("text") or ""

            # Fallback to OCR if needed
            if len(text.strip()) < Config.OCR_THRESHOLD:
                mat = fitz.Matrix(Config.OCR_DPI / 72.0, Config.OCR_DPI / 72.0)
                pix = page.get_pixmap(matrix=mat, alpha=False)
                img_bytes = pix.tobytes("png")
                img = Image.open(io.BytesIO(img_bytes))
                try:
                    ocr_text = pytesseract.image_to_string(img, lang=self.ocr_lang)
                    text = ocr_text or text
                except Exception:
                    pass

            text = re.sub(r"\s+", " ", text).strip()
            full_text_list.append(text)
            pages_lines.append(text.split("\n"))

        full_text = "\n".join([p for p in full_text_list if p])
        return full_text, pages_lines


# ============================================================
#                       TAG MATCHING
# ============================================================
class TagMatcher:
    VALID_SUFFIXES = {'A', 'B', 'C', 'D', 'E', 'F', 'G', 'H', 'I', 'J', 'K', 'L', 'M','N', 'O', 'P', 'Q', 'R', 'S', 'T', 'U', 'V', 'W', 'X', 'Y', 'Z'
,"/A","/B","/C","/D","AB","A/B", "A/C", "A/D", "B/C", "B/D", "C/D","A/B/C", "A/B/D", "B/C/D", "A/C/D"}

    def __init__(self, valid_suffixes=None, context_window=None):
        self.valid_suffixes = valid_suffixes or self.VALID_SUFFIXES
        self.context_window = context_window

    @staticmethod
    def _split_tag_suffix(search_tag: str, valid_suffixes):
        for suf in sorted(valid_suffixes, key=len, reverse=True):
            if search_tag.endswith(suf):
                return search_tag[:-len(suf)], suf
        return search_tag, None

    # ========================================================
    #          UPDATED TOKEN-BY-TOKEN MATCH ENGINE
    #          (EXACT MATCH IS LAST PRIORITY)
    # ======================================================== 
    def find_matches_for_tag(self, tag, pages_lines):

        findings = []
        references = []
        result_set = set()
        priority2_matched_anywhere = False


        suffixes_escaped = sorted([re.escape(s) for s in self.valid_suffixes],
                                  key=len, reverse=True)
        suffix_alt = '(?:' + '|'.join(suffixes_escaped) + ')'

        base_tag, expected_suffix = self._split_tag_suffix(tag, self.valid_suffixes)

        # Pre-compiled patterns
        pattern_exact_tag =re.compile(rf"(?:^|(?<=[\s(])){re.escape(tag)}(?:$|(?=[\s)]))")
        pattern_attached_suffix = re.compile(rf"{re.escape(tag)}{suffix_alt}[^\s)]*")
        pattern_space_suffix = re.compile(rf"{re.escape(tag)} {suffix_alt} ")
        pattern_base_only = re.compile(rf"{re.escape(base_tag)} ")

        # ----------------------------------------------------
        #                MAIN DOCUMENT SCAN
        # ----------------------------------------------------
        for page_lines in pages_lines:
            for line in page_lines:
                line_strip = line.strip()
                if not line_strip:
                    continue

                i = 0
                length = len(line_strip)

                while i < length:
                    substring = line_strip[i:]
                    matched = False
                    
                    # PRIORITY 2 — base + space suffix
                    if not matched:
                        m = pattern_space_suffix.match(substring)
                        if m:
                            findings.append(m.group())
                            references.append(line_strip)
                            result_set.add("Yes,with space suffix")
                            i += len(m.group())
                            matched = True

                            priority2_matched_anywhere = True

                    # PRIORITY 1 — base + attached suffix
                    m = pattern_attached_suffix.match(substring)
                    if m:
                        findings.append(m.group())
                        references.append(line_strip)
                        result_set.add("Yes, with suffix")
                        i += len(m.group())
                        matched = True


                    # PRIORITY 3 — EXACT MATCH (LAST)
                    if not matched and not priority2_matched_anywhere:
                        m = pattern_exact_tag.match(substring)
                        if m:
                            findings.append(m.group())
                            references.append(line_strip)
                            result_set.add("Yes")
                            i += len(m.group())
                            matched = True

                    # PRIORITY 4 — base only OR base-with-last-letter-dropped (if expecting suffix)
                    if not matched:
                        m = pattern_base_only.match(substring)
                        if m and expected_suffix:
                            findings.append(m.group())
                            references.append(line_strip)
                            result_set.add("Yes,without suffix")
                            i += len(m.group())
                            matched = True

                        # NEW LOGIC — If original tag ends with alphabet, try tag minus last letter
                        if (not matched 
                            and tag[-1].isalpha() 
                            and len(base_tag) > 1):  # ensure we have something left

                            # Drop the final alphabet from base Tag
                            shortened_tag = re.escape(tag[:-1])

                            pattern_shortened = re.compile(rf"{re.escape(shortened_tag)} ")

                            m2 = pattern_shortened.match(substring)
                            if m2:
                                findings.append(m2.group())
                                references.append(line_strip)
                                result_set.add("Yes,without suffix")
                                i += len(m2.group())
                                matched = True
                    # If nothing matches → move forward
                    if not matched:
                        i += 1




        # ----------------------------------------------------
        #                 FINAL RESULT SETTING
        # ----------------------------------------------------
        if not findings:
            return {
                "tag": tag,
                "findings": ["Not found"],
                "references": ["-"],
                "result": "No"
            }

        
            
        if "Yes" in result_set:
            final_result = "Yes"
        elif "Yes,with space suffix" in result_set:
            final_result = "Yes, with space suffix"
        elif "Yes, with suffix" in result_set:
            final_result = "Yes, with suffix"
        elif "Yes,without suffix" in result_set:
            final_result = "Yes,without suffix"
        elif "Yes" in result_set:
            final_result = "Yes"
        else:
            final_result = "No"
            

        return {
            "tag": tag,
            "findings": findings,
            "references": references,
            "result": final_result
        }


# ============================================================
#                    EXCEL EXPORT ENGINE
# ============================================================
class ExcelExporter:
    EXCEL_COLUMNS = ["Searching Tag", "Findings", "Reference", "Searching Document", "Result"]

    @staticmethod
    def save(results, pdf_path):
        if not results:
            messagebox.showwarning("No results", "No results to save.")
            return

        file_path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")]
        )
        if not file_path:
            return

        search_doc_name = os.path.basename(pdf_path)

        df_rows = []
        for res in results:
            combined_findings = "; ".join(res["findings"])
            combined_refs = "; ".join(res["references"])
            df_rows.append({
                "Searching Tag": res["tag"],
                "Findings": combined_findings,
                "Reference": combined_refs,
                "Searching Document": search_doc_name,
                "Result": res["result"]
            })

        df_new = pd.DataFrame(df_rows, columns=ExcelExporter.EXCEL_COLUMNS)

        if os.path.exists(file_path):
            existing = pd.read_excel(file_path, engine="openpyxl")
            empty = pd.DataFrame([[""] * len(existing.columns)], columns=existing.columns)
            combined = pd.concat([existing, empty, df_new], ignore_index=True)
            combined.to_excel(file_path, index=False, engine="openpyxl")
        else:
            df_new.to_excel(file_path, index=False, engine="openpyxl")

        wb = load_workbook(file_path)
        ws = wb.active
        fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
        col_idx = 2
        for row in range(2, ws.max_row + 1):
            cell = ws.cell(row=row, column=col_idx)
            if cell.value:
                cell.fill = fill
        wb.save(file_path)
        messagebox.showinfo("Saved", f"Results saved to:\n{file_path}")


# ============================================================
#                THREAD WORKER
# ============================================================
class ProcessThread(threading.Thread):
    def __init__(self, pdf_path, tags, result_q, status_q, ocr_lang, context_window):
        super().__init__(daemon=True)
        self.pdf_path = pdf_path
        self.tags = tags
        self.result_q = result_q
        self.status_q = status_q
        self.ocr_lang = ocr_lang
        self.context_window = context_window

    def run(self):
        try:
            self.status_q.put(("status", "Extracting text from PDF..."))
            extractor = PDFExtractor(self.ocr_lang)
            full_text, pages_lines = extractor.extract_text(self.pdf_path)

            matcher = TagMatcher(context_window=self.context_window)

            results = []
            for tag in self.tags:
                if not tag.strip():
                    continue
                self.status_q.put(("status", f"Searching: {tag.strip()}"))
                res = matcher.find_matches_for_tag(tag.strip(), pages_lines)
                results.append(res)

            self.result_q.put(("done", results, full_text))
            self.status_q.put(("status", "Completed"))

        except Exception as e:
            self.status_q.put(("error", str(e)))


# ============================================================
#                      GUI APPLICATION
# ============================================================
class TagCheckerApp:
    def __init__(self, master):
        self.root = master
        self.root.title("PDF Tag Checker — Dark Mode")
        self.root.geometry("1000x700")
        self.style = Style(theme="darkly")

        self.result_q = queue.Queue()
        self.status_q = queue.Queue()
        self.result_rows = []
        self.full_text = ""

        # Inputs
        top = tb.Frame(master, padding=12)
        top.pack(fill="x")
        tb.Label(top, text="Tags (comma-separated):", font=("Segoe UI", 10, "bold")).grid(row=0, column=0, sticky="w")
        self.tags_var = StringVar()
        self.tags_entry = tb.Entry(top, textvariable=self.tags_var, width=80)
        self.tags_entry.grid(row=0, column=1, padx=8, pady=6, sticky="w")

        tb.Label(top, text="PDF file:", font=("Segoe UI", 10, "bold")).grid(row=1, column=0, sticky="w")
        self.pdf_var = StringVar()
        self.pdf_entry = tb.Entry(top, textvariable=self.pdf_var, width=68)
        self.pdf_entry.grid(row=1, column=1, padx=8, pady=6, sticky="w")
        tb.Button(top, text="Browse", command=self.browse_pdf).grid(row=1, column=2, padx=6, pady=6)

        tb.Label(top, text="OCR language:", font=("Segoe UI", 10, "bold")).grid(row=2, column=0, sticky="w")
        self.ocr_var = StringVar(value=Config.OCR_LANG_DEFAULT)
        self.ocr_entry = tb.Entry(top, textvariable=self.ocr_var, width=20)
        self.ocr_entry.grid(row=2, column=1, sticky="w", padx=8, pady=6)

        opts = tb.Frame(master, padding=(12, 6))
        opts.pack(fill="x")
        self.context_var = IntVar(value=Config.CONTEXT_WORDS_DEFAULT)
        tb.Label(opts, text="Context words:").pack(side="left")
        tb.Spinbox(opts, from_=0, to=10, width=4, textvariable=self.context_var).pack(side="left", padx=(6, 12))

        # Buttons
        btns = tb.Frame(master, padding=(12, 6))
        btns.pack(fill="x")
        self.start_btn = tb.Button(btns, text="Start", command=self.start_process, bootstyle="success")
        self.start_btn.pack(side="left", padx=6)
        self.clear_btn = tb.Button(btns, text="Clear", command=self.clear_results)
        self.clear_btn.pack(side="left", padx=6)
        self.save_btn = tb.Button(btns, text="Save to Excel", command=self.save_to_excel, bootstyle="secondary")
        self.save_btn.pack(side="left", padx=6)
        self.exit_btn = tb.Button(btns, text="Exit", command=self.root.quit, bootstyle="danger")
        self.exit_btn.pack(side="left", padx=6)

        # Progress bar
        self.progress = tb.Progressbar(master, mode="indeterminate")
        self.progress.pack(fill="x", padx=12, pady=(6, 2))
        self.status_var = StringVar(value="Idle")
        tb.Label(master, textvariable=self.status_var, font=("Segoe UI", 9, "italic")).pack(anchor="w", padx=12)

        # Result Treeview
        res_frame = tb.Frame(master, padding=12)
        res_frame.pack(fill="both", expand=True)
        columns = ("Searching Tag", "Result", "Findings Preview")
        self.tree = tb.Treeview(res_frame, columns=columns, show="headings", height=14)
        for c in columns:
            self.tree.heading(c, text=c)
        self.tree.column("Searching Tag", width=220, anchor="w")
        self.tree.column("Result", width=140, anchor="center")
        self.tree.column("Findings Preview", width=600, anchor="w")
        self.tree.bind("<<TreeviewSelect>>", self.on_select)
        self.tree.grid(row=0, column=0, sticky="nsew")
        vsb = tb.Scrollbar(res_frame, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscroll=vsb.set)
        vsb.grid(row=0, column=1, sticky="ns")
        res_frame.rowconfigure(0, weight=1)
        res_frame.columnconfigure(0, weight=1)

        # Detail Text
        detail = tb.Labelframe(master, text="Finding detail (select a row)", padding=8)
        detail.pack(fill="both", padx=12, pady=(0, 12))
        self.detail_text = Text(detail, height=7, wrap="word", font=("Consolas", 10))
        self.detail_text.pack(fill="both", expand=True)
        self.detail_text.configure(state="disabled")

        self.root.after(200, self._poll_queues)

    # ----------------------------------------------------------
    def browse_pdf(self):
        path = filedialog.askopenfilename(filetypes=[("PDF files", "*.pdf"), ("All files", "*.*")])
        if path:
            self.pdf_var.set(path)

    def start_process(self):
        tags_raw = self.tags_var.get().strip()
        pdf_path = self.pdf_var.get().strip()
        ocr_lang = self.ocr_var.get().strip() or Config.OCR_LANG_DEFAULT
        context_w = int(self.context_var.get() or Config.CONTEXT_WORDS_DEFAULT)

        if not tags_raw:
            messagebox.showwarning("Input required", "Enter comma-separated tags.")
            return
        if not pdf_path or not os.path.isfile(pdf_path):
            messagebox.showwarning("PDF required", "Select a valid PDF file.")
            return

        tags = [t.strip() for t in tags_raw.split(",") if t.strip()]
        self.clear_results()
        self.progress.start(10)
        self.status_var.set("Starting...")

        worker = ProcessThread(
            pdf_path=pdf_path,
            tags=tags,
            result_q=self.result_q,
            status_q=self.status_q,
            ocr_lang=ocr_lang,
            context_window=context_w
        )
        worker.start()

    def _poll_queues(self):
        try:
            while True:
                msg = self.status_q.get_nowait()
                kind = msg[0]
                if kind == "status":
                    self.status_var.set(msg[1])
                elif kind == "error":
                    self.progress.stop()
                    messagebox.showerror("Error", msg[1])
                    self.status_var.set("Error")
        except queue.Empty:
            pass

        try:
            while True:
                item = self.result_q.get_nowait()
                if item[0] == "done":
                    results, full_text = item[1], item[2]
                    self.on_done(results, full_text)
        except queue.Empty:
            pass

        self.root.after(200, self._poll_queues)

    def on_done(self, results, full_text):
        self.progress.stop()
        self.status_var.set("Completed")
        self.full_text = full_text
        self.result_rows = results
        for r in results:
            preview = "; ".join(r["findings"])
            if len(preview) > 220:
                preview = preview[:220] + "..."
            self.tree.insert("", "end", values=(r["tag"], r["result"], preview))
        messagebox.showinfo("Done", f"Processed {len(results)} tags.")

    def on_select(self, event):
        sel = self.tree.selection()
        if not sel:
            return
        idx = self.tree.index(sel[0])
        row = self.result_rows[idx]

        self.detail_text.configure(state="normal")
        self.detail_text.delete("1.0", "end")

        txt = f"Searching Tag: {row['tag']}\nResult: {row['result']}\n\nFindings:\n"
        for f, ref in zip(row["findings"], row["references"]):
            txt += f"{f} | Reference: {ref}\n"

        self.detail_text.insert("1.0", txt)

        for f in row["findings"]:
            idx_start = "1.0"
            while True:
                pos = self.detail_text.search(f, idx_start, stopindex="end")
                if not pos:
                    break
                idx_end = f"{pos}+{len(f)}c"
                self.detail_text.tag_add("highlight", pos, idx_end)
                idx_start = idx_end

        self.detail_text.tag_config("highlight", background=Config.HIGHLIGHT_COLOR)
        self.detail_text.configure(state="disabled")

    def clear_results(self):
        for it in self.tree.get_children():
            self.tree.delete(it)

        self.detail_text.configure(state="normal")
        self.detail_text.delete("1.0", "end")
        self.detail_text.configure(state="disabled")

        self.result_rows = []
        self.full_text = ""
        self.status_var.set("Idle")

    def save_to_excel(self):
        ExcelExporter.save(self.result_rows, self.pdf_var.get().strip())


# ============================================================
#                         MAIN
# ============================================================
def main():
    root = tb.Window(themename="darkly")
    app = TagCheckerApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()




