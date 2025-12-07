import customtkinter as ctk
from tkinter import filedialog, messagebox
import google.generativeai as genai
from docx import Document
from docx.shared import Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
import pandas as pd
import io
import os
import threading
import time
import re
import csv
import pypdf

# --- PHIÊN BẢN ỨNG DỤNG ---
APP_VERSION = "2.2" 

# Map thủ công mime types
MIME_MAPPING = {
    ".pdf": "application/pdf",
    ".jpg": "image/jpeg",
    ".jpeg": "image/jpeg",
    ".png": "image/png",
    ".webp": "image/webp"
}

class UniversalConverterApp(ctk.CTk):
    def __init__(self, api_key): 
        super().__init__()
        self.api_key = api_key 
        self.title(f"Công cụ chuyển đổi PDF - BVDKKV Cầu Ngang - Ver {APP_VERSION}")
        self.geometry("950x600")
        self.grid_columnconfigure(0, weight=1)

        self.file_path = None
        self.total_pages = 0
        self.start_page = ctk.StringVar()
        self.end_page = ctk.StringVar()

        self.setup_ui()

    def setup_ui(self):
        self.header_frame = ctk.CTkFrame(self, corner_radius=10)
        self.header_frame.grid(row=0, column=0, padx=20, pady=10, sticky="ew")
        
        ctk.CTkLabel(self.header_frame, text="CHUYỂN ĐỔI TÀI LIỆU HÀNH CHÍNH (AI OCR)", 
                    font=ctk.CTkFont(size=20, weight="bold")).pack(pady=10)
        
        mask_key = self.api_key[:5] + "..." + self.api_key[-4:] if self.api_key else "Chưa có Key"
        ctk.CTkLabel(self.header_frame, text=f"Trạng thái: Đã kết nối API ({mask_key})", 
                   text_color="#2CC985").pack(pady=(0, 10))

        self.control_frame = ctk.CTkFrame(self)
        self.control_frame.grid(row=2, column=0, padx=20, pady=10, sticky="ew")

        self.btn_select = ctk.CTkButton(self.control_frame, text="Chọn File (PDF, Ảnh)", 
                                      command=self.select_file, height=40, font=ctk.CTkFont(size=14, weight="bold"))
        self.btn_select.grid(row=0, column=0, padx=20, pady=20, sticky="w")

        self.label_file = ctk.CTkLabel(self.control_frame, text="Chưa chọn file", text_color="gray")
        self.label_file.grid(row=0, column=1, padx=10, pady=20, sticky="w")

        self.page_frame = ctk.CTkFrame(self.control_frame, fg_color="transparent")
        self.page_frame.grid(row=1, column=0, columnspan=2, padx=20, pady=(0, 20), sticky="ew")
        
        ctk.CTkLabel(self.page_frame, text="Phạm vi trang (PDF):").pack(side="left", padx=(0, 10))
        self.entry_start = ctk.CTkEntry(self.page_frame, width=60, placeholder_text="1", textvariable=self.start_page, state="disabled")
        self.entry_start.pack(side="left")
        ctk.CTkLabel(self.page_frame, text="đến").pack(side="left", padx=5)
        self.entry_end = ctk.CTkEntry(self.page_frame, width=60, placeholder_text="End", textvariable=self.end_page, state="disabled")
        self.entry_end.pack(side="left")

        self.label_page_info = ctk.CTkLabel(self.page_frame, text="(Để trống = Toàn bộ)", 
                                          text_color="gray", font=ctk.CTkFont(size=12, slant="italic"))
        self.label_page_info.pack(side="left", padx=15)

        # 3. Log Box
        self.log_box = ctk.CTkTextbox(self, height=200)
        self.log_box.grid(row=3, column=0, padx=20, pady=10, sticky="nsew")
        self.log_box.configure(state="disabled")

        self.progress_bar = ctk.CTkProgressBar(self)
        self.progress_bar.grid(row=4, column=0, padx=20, pady=(0, 10), sticky="ew")
        self.progress_bar.set(0)

        self.btn_convert = ctk.CTkButton(self, text="CHUYỂN ĐỔI & LƯU FILE...", command=self.start_conversion_flow,
                                       fg_color="#2CC985", hover_color="#229A65", height=50,
                                       font=ctk.CTkFont(size=16, weight="bold"))
        self.btn_convert.grid(row=5, column=0, padx=20, pady=20, sticky="ew")

    def log(self, message):
        self.after(0, self._log_internal, message)

    def _log_internal(self, message):
        self.log_box.configure(state="normal")
        self.log_box.insert("end", f"> {message}\n")
        self.log_box.see("end")
        self.log_box.configure(state="disabled")

    def select_file(self):
        filename = filedialog.askopenfilename(filetypes=[("Tất cả", "*.pdf *.jpg *.jpeg *.png *.webp")])
        if filename:
            self.file_path = filename
            ext = os.path.splitext(filename)[1].lower()
            if ext == ".pdf":
                try:
                    reader = pypdf.PdfReader(filename)
                    self.total_pages = len(reader.pages)
                    info_text = f"{os.path.basename(filename)} - Tổng: {self.total_pages} trang"
                    self.entry_start.configure(state="normal")
                    self.entry_end.configure(state="normal")
                except:
                    info_text = f"Lỗi đọc PDF"
                    self.total_pages = 0
            else:
                info_text = os.path.basename(filename)
                self.total_pages = 0
                self.entry_start.configure(state="disabled")
                self.entry_end.configure(state="disabled")
            self.label_file.configure(text=info_text, text_color="#4CB5F5")
            self.log(f"Đầu vào: {info_text}")

    def start_conversion_flow(self):
        if not self.api_key:
            messagebox.showerror("Lỗi", "Không tìm thấy API Key! Vui lòng đăng nhập lại.")
            return
        if not self.file_path:
            messagebox.showerror("Lỗi", "Vui lòng chọn file!")
            return

        base_name = os.path.splitext(os.path.basename(self.file_path))[0]
        save_path = filedialog.asksaveasfilename(
            confirmoverwrite=True, defaultextension=".docx", initialfile=base_name,
            filetypes=[("Microsoft Word", "*.docx"), ("Microsoft Excel", "*.xlsx")]
        )
        if not save_path: return

        self.btn_convert.configure(state="disabled", text="Đang xử lý...")
        self.progress_bar.start()
        threading.Thread(target=self.process_conversion, args=(save_path,), daemon=True).start()

    def process_conversion(self, save_path):
        temp_pdf_path = None
        try:
            genai.configure(api_key=self.api_key)
            upload_path = self.file_path
            
            if self.file_path.lower().endswith(".pdf") and (self.start_page.get() or self.end_page.get()):
                self.log("Đang xử lý phạm vi trang...")
                try:
                    raw_s = self.start_page.get().strip()
                    raw_e = self.end_page.get().strip()
                    s = int(raw_s) if raw_s else 1
                    e = int(raw_e) if raw_e else self.total_pages
                    if s < 1: s = 1
                    if e > self.total_pages: e = self.total_pages
                    if s > e: s = e 

                    if not (s == 1 and e == self.total_pages):
                        self.log(f"Đang trích xuất trang {s} đến {e}...")
                        reader = pypdf.PdfReader(self.file_path)
                        writer = pypdf.PdfWriter()
                        for i in range(s-1, e): writer.add_page(reader.pages[i])
                        temp_pdf_path = f"temp_{int(time.time())}.pdf"
                        with open(temp_pdf_path, "wb") as f: writer.write(f)
                        upload_path = temp_pdf_path
                except Exception as ex:
                    self.log(f"Lỗi cắt trang: {ex}. Xử lý toàn bộ.")

            # --- DÙNG BẢN 1.5 FLASH (ỔN ĐỊNH) ---
            self.log("Đang kết nối AI (Model: 2.5 Flash)...")
            model_name = "gemini-2.5-flash" 
            
            uploaded_file = genai.upload_file(upload_path, mime_type="application/pdf" if upload_path.endswith(".pdf") else "image/jpeg")
            while uploaded_file.state.name == "PROCESSING":
                time.sleep(1)
                uploaded_file = genai.get_file(uploaded_file.name)
            
            if uploaded_file.state.name == "FAILED": raise Exception("AI từ chối file")

            model = genai.GenerativeModel(model_name=model_name)
            
            if save_path.endswith(".docx"):
                self.process_to_word(model, uploaded_file, save_path)
            elif save_path.endswith(".xlsx"):
                self.process_to_excel(model, uploaded_file, save_path)

        except Exception as e:
            self.log(f"LỖI: {str(e)}")
            msg = str(e)
            if "429" in msg:
                msg = f"Hệ thống đang bận (429). Vui lòng đợi 1 phút."
            elif "Permission denied" in msg:
                msg = "Không thể ghi file! File đang mở. Vui lòng đóng Excel/Word."
            self.after(0, lambda: messagebox.showerror("Lỗi", msg))
        finally:
            self.after(0, lambda: self.btn_convert.configure(state="normal", text="CHUYỂN ĐỔI..."))
            self.after(0, self.progress_bar.stop)
            if temp_pdf_path: 
                try: os.remove(temp_pdf_path) 
                except: pass

    def get_unique_filename(self, filepath):
        if not os.path.exists(filepath):
            return filepath
        base, ext = os.path.splitext(filepath)
        counter = 1
        new_path = f"{base}_{counter}{ext}"
        while os.path.exists(new_path):
            counter += 1
            new_path = f"{base}_{counter}{ext}"
        return new_path

    # ================= LOGIC WORD (HTML PARSING) =================
    def process_to_word(self, model, uploaded_file, save_path):
        try:
            with open(save_path, 'a'): pass
        except PermissionError:
            save_path = self.get_unique_filename(save_path)
            self.log(f"-> File đang mở, đổi tên thành: {os.path.basename(save_path)}")

        prompt = """
        Bạn là chuyên gia soạn thảo văn bản hành chính Việt Nam .
        Nhiệm vụ: Chuyển đổi file này sang Markdown sao cho giống hệt bố cục gốc.
        QUY TẮC CẤU TRÚC (BẮT BUỘC):
        1. **HEADER (QUỐC HIỆU & TÊN CƠ QUAN):**
           - Đây là phần quan trọng nhất. LUÔN LUÔN đặt vào **MARKDOWN TABLE 2 CỘT**.
           - Cột 1: Tên cơ quan chủ quản, tên cơ quan ban hành (VD: UBND TỈNH...).
           - Cột 2: Quốc hiệu, Tiêu ngữ (CỘNG HÒA...), Địa danh ngày tháng.
           - **Ví dụ mẫu Output:**
             | UBND TỈNH VĨNH LONG<br>UBND XÃ HƯNG MỸ | CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM<br>Độc lập - Tự do - Hạnh phúc |
             | Số: 111/2025/TLKT | Hưng Mỹ, ngày 04 tháng 11 năm 2025 |

        2. **FOOTER (CHỮ KÝ):**
           - Bắt buộc đặt vào **BẢNG MARKDOWN**.
           - Chia cột tương ứng vị trí người ký (Trái/Phải).

        3. **NỘI DUNG CHÍNH:** Giữ nguyên text, in đậm, in nghiêng.
        4. **Output:** Chỉ trả về Markdown raw. KHÔNG thêm lời dẫn.
        """
        
        self.log("Đang phân tích cấu trúc...")
        response = model.generate_content([uploaded_file, prompt])
        content = response.text

        self.log("Đang tạo file Word...")
        doc = Document()
        style = doc.styles['Normal']
        style.font.name = 'Times New Roman'
        style.font.size = Pt(13)
        style.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        style.paragraph_format.line_spacing = 1.15

        lines = [line for line in content.split('\n') if not line.strip().startswith('```')]
        
        table_buffer = []
        in_table = False

        for line in lines:
            stripped_line = line.strip()
            # Lọc rác
            if re.match(r'^[-_]{3,}$', stripped_line): continue

            is_table_row = stripped_line.startswith('|') and stripped_line.endswith('|')
            if not is_table_row and '|' in stripped_line and len(stripped_line.split('|')) >= 2:
                 if any(k in stripped_line.upper() for k in ["CỘNG HÒA", "UBND", "ĐỘC LẬP", "HẠNH PHÚC"]):
                      stripped_line = f"|{stripped_line}" if not stripped_line.startswith('|') else stripped_line
                      if not stripped_line.endswith('|'): stripped_line += '|'
                      is_table_row = True

            if is_table_row:
                table_buffer.append(stripped_line)
                in_table = True
                continue
            
            if in_table and not is_table_row:
                self.process_table_buffer(doc, table_buffer)
                table_buffer = []
                in_table = False
            
            if not stripped_line: continue

            if stripped_line.startswith('# '):
                p = doc.add_heading(stripped_line[2:], level=1)
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                p.style.font.name = 'Times New Roman'
                p.style.font.color.rgb = RGBColor(0,0,0)
                for run in p.runs: run.font.bold = True; run.font.all_caps = True
            elif stripped_line.startswith('## '):
                p = doc.add_heading(stripped_line[3:], level=2)
                p.style.font.name = 'Times New Roman'
                p.style.font.color.rgb = RGBColor(0,0,0)
            elif stripped_line.startswith('* ') or stripped_line.startswith('- '):
                p = doc.add_paragraph(style='List Bullet')
                self.add_rich_text(p, stripped_line[2:])
            else:
                p = doc.add_paragraph()
                self.add_rich_text(p, stripped_line)

        if in_table and table_buffer:
            self.process_table_buffer(doc, table_buffer)

        doc.save(save_path)
        self.log(f"Hoàn tất: {save_path}")
        self.after(0, lambda: messagebox.showinfo("Thành công", f"Đã lưu Word tại:\n{save_path}"))

    def process_table_buffer(self, doc, table_buffer):
        clean_rows = [r for r in table_buffer if not set(r.replace('|','').strip()).issubset({'-',':',' '})]
        if not clean_rows: return
        max_cols = max([len(row.strip('|').split('|')) for row in clean_rows])
        parsed_rows = [[c.strip() for c in row.strip('|').split('|')] for row in clean_rows]
        
        table = doc.add_table(rows=len(parsed_rows), cols=max_cols)
        full_text = " ".join(table_buffer).upper()
        is_layout = any(k in full_text for k in ["CỘNG HÒA", "UBND", "ĐỘC LẬP", "HẠNH PHÚC", "KÝ TÊN", "TRÍCH LỤC"])

        if is_layout: self.set_table_border_none(table)
        else: table.style = 'Table Grid'

        for i, cells in enumerate(parsed_rows):
            for j, text in enumerate(cells):
                if j < len(table.rows[i].cells):
                    cell = table.rows[i].cells[j]
                    cell.text = ""
                    p = cell.paragraphs[0]
                    self.add_rich_text(p, text)
                    if is_layout: p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    else: p.alignment = WD_ALIGN_PARAGRAPH.LEFT

    def set_table_border_none(self, table):
        for row in table.rows:
            for cell in row.cells:
                tcPr = cell._tc.get_or_add_tcPr()
                existing = tcPr.find(qn('w:tcBorders'))
                if existing is not None: tcPr.remove(existing)
                tcBorders = OxmlElement('w:tcBorders')
                for border in ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']:
                    el = OxmlElement(f'w:{border}')
                    el.set(qn('w:val'), 'nil')
                    tcBorders.append(el)
                tcPr.append(tcBorders)

    def add_rich_text(self, paragraph, text):
        text = re.sub(r'<(div|span|img)[^>]*>', '', text, flags=re.IGNORECASE)
        text = re.sub(r'</(div|span)>', '', text, flags=re.IGNORECASE)
        text = text.replace('<br>', '\n').replace('<br/>', '\n')
        text = re.sub(r'```[a-z]*', '', text) 
        text = re.sub(r'\*\*(.*?)\*\*', r'<b>\1</b>', text)
        text = re.sub(r'\*(.*?)\*', r'<i>\1</i>', text)

        tokens = re.split(r'(</?[biu]>)', text)
        is_bold = False; is_underline = False; is_italic = False
        
        for token in tokens:
            if not token: continue 
            lower = token.lower()
            if lower == "<b>": is_bold = True
            elif lower == "</b>": is_bold = False
            elif lower == "<i>": is_italic = True
            elif lower == "</i>": is_italic = False
            elif lower == "<u>": is_underline = True
            elif lower == "</u>": is_underline = False
            elif re.match(r'^</?[biu]>$', lower): pass
            else:
                sub_lines = token.split('\n')
                for idx, line in enumerate(sub_lines):
                    if line:
                        run = paragraph.add_run(line)
                        run.font.name = 'Times New Roman'
                        run.bold = is_bold
                        run.underline = is_underline
                        run.italic = is_italic
                    if idx < len(sub_lines) - 1:
                        paragraph.add_run('\n')

    # ================= LOGIC EXCEL =================
    def process_to_excel(self, model, uploaded_file, save_path):
        try:
            with open(save_path, 'a'): pass
        except PermissionError:
            save_path = self.get_unique_filename(save_path)
            self.log(f"-> File đang mở, đổi tên thành: {os.path.basename(save_path)}")

        prompt =  """
        Nhiệm vụ: Trích xuất toàn bộ dữ liệu bảng biểu trong tài liệu thành dạng cấu trúc bảng.
        YÊU CẦU ĐỊNH DẠNG:
        1. Bỏ qua văn bản hành chính.
        2. Sử dụng dấu gạch đứng '|' làm dấu phân cách cột (Delimiter).
        3. KHÔNG thêm bất kỳ lời dẫn hay giải thích nào.
        """
        self.log("Đang trích xuất dữ liệu bảng (Excel)...")
        response = model.generate_content([uploaded_file, prompt])
        
        csv_text = response.text
        csv_text = re.sub(r'^```[a-zA-Z]*\n', '', csv_text) 
        csv_text = re.sub(r'\n```$', '', csv_text) 
        csv_text = csv_text.strip()

        try:
            f = io.StringIO(csv_text)
            reader = csv.reader(f, delimiter='|')
            data = list(reader)

            if not data:
                raise Exception("Không tìm thấy dữ liệu bảng.")

            max_cols = 0
            for row in data:
                if len(row) > max_cols: max_cols = len(row)
            
            normalized = []
            for row in data:
                if len(row) < max_cols:
                    row += [''] * (max_cols - len(row))
                clean_row = [cell.strip() for cell in row]
                normalized.append(clean_row)

            df = pd.DataFrame(normalized)
            df.to_excel(save_path, index=False, header=False)
            
            self.log(f"Hoàn tất: {save_path}")
            self.after(0, lambda: messagebox.showinfo("Thành công", f"Đã xuất Excel tại:\n{save_path}"))
        except Exception as e:
            self.log(f"Lỗi Excel: {e}")
            self.after(0, lambda: messagebox.showerror("Lỗi", "Không thể tạo file Excel. Dữ liệu AI trả về không đúng cấu trúc."))