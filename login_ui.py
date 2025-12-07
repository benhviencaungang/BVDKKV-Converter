import customtkinter as ctk
from tkinter import messagebox
import requests
import threading
import subprocess
import sys
import urllib3

# Tắt cảnh báo bảo mật
urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

# --- CẤU HÌNH API ---
# !!! QUAN TRỌNG: Thay link này bằng Web App URL của bạn từ Google Apps Script !!!
GAS_API_URL = "https://script.google.com/macros/s/AKfycbzzUGH16_LnlQhYdZxwVbvWwUbMqkbSi7cBa7WGLPwIBRYhT9Cd8FoNZLbSpggfiKqU/exec" 

class LoginApp(ctk.CTk):
    def __init__(self):
        super().__init__()

        self.title("Đăng nhập Hệ thống - BVDKKV Cầu Ngang")
        self.geometry("450x480")
        self.resizable(False, False)
        
        # Biến trạng thái
        self.is_logged_in = False
        self.gemini_api_key = None
        self.device_id = self.get_real_device_id() # Lấy ID máy ngay khi khởi động

        self.setup_ui()

    def get_real_device_id(self):
        """Lấy UUID phần cứng (Mainboard) để định danh thiết bị"""
        try:
            if sys.platform == "win32":
                cmd = "wmic csproduct get uuid"
                uuid = subprocess.check_output(cmd, shell=True).decode().split('\n')[1].strip()
                return uuid
            else:
                import uuid
                return str(uuid.getnode())
        except Exception:
            return "UNKNOWN_DEVICE_ID"

    def setup_ui(self):
        self.label_title = ctk.CTkLabel(self, text="HỆ THỐNG ĐĂNG NHẬP", 
                                      font=ctk.CTkFont(size=24, weight="bold"))
        self.label_title.pack(pady=(30, 5))
        
        ctk.CTkLabel(self, text="(Xác thực tài khoản & Thiết bị)", 
                   font=ctk.CTkFont(size=12)).pack(pady=(0, 20))

        self.entry_user = ctk.CTkEntry(self, placeholder_text="Tên đăng nhập", width=300, height=45)
        self.entry_user.pack(pady=10)

        self.entry_pass = ctk.CTkEntry(self, placeholder_text="Mật khẩu", show="*", width=300, height=45)
        self.entry_pass.pack(pady=10)

        self.btn_login = ctk.CTkButton(self, text="ĐĂNG NHẬP", width=300, height=50,
                                     command=self.handle_login,
                                     fg_color="#1F6AA5", hover_color="#144870",
                                     font=ctk.CTkFont(size=14, weight="bold"))
        self.btn_login.pack(pady=20)

        self.frame_cpu = ctk.CTkFrame(self, fg_color="transparent")
        self.frame_cpu.pack(pady=10)

        # Nút copy ID
        display_id = self.device_id[:15] + "..." if len(self.device_id) > 15 else self.device_id
        self.btn_copy_id = ctk.CTkButton(self.frame_cpu, text=f"Copy ID Máy: {display_id}", 
                                       command=self.copy_cpu_id,
                                       width=220, height=30,
                                       fg_color="#555555", hover_color="#333333")
        self.btn_copy_id.pack()
        
        ctk.CTkLabel(self.frame_cpu, text="Gửi ID này cho Admin để cấp quyền truy cập", 
                   text_color="gray", font=ctk.CTkFont(size=11)).pack(pady=2)

        self.label_status = ctk.CTkLabel(self, text="", text_color="red")
        self.label_status.pack(pady=5)
        
        self.bind('<Return>', lambda event: self.handle_login())

    def copy_cpu_id(self):
        self.clipboard_clear()
        self.clipboard_append(self.device_id)
        self.label_status.configure(text="Đã copy ID máy! Hãy gửi cho quản trị viên.", text_color="#2CC985")

    def handle_login(self):
        user = self.entry_user.get().strip()
        pwd = self.entry_pass.get().strip()

        if not user or not pwd:
            self.label_status.configure(text="Vui lòng nhập đủ thông tin!", text_color="red")
            return

        self.btn_login.configure(state="disabled", text="Đang xác thực...")
        self.label_status.configure(text="Đang kết nối đến máy chủ...", text_color="#2CC985")
        
        threading.Thread(target=self.check_login_api, args=(user, pwd), daemon=True).start()

    def check_login_api(self, user, pwd):
        try:
            params = { "user": user, "pass": pwd, "cpu_id": self.device_id }
            response = requests.get(GAS_API_URL, params=params, timeout=15, verify=False)
            
            try:
                data = response.json()
            except ValueError:
                print("Server Error Content:", response.text[:200])
                raise Exception("Lỗi Server (Phản hồi không hợp lệ). Kiểm tra lại Web App URL.")

            if data.get("status") == "success":
                self.gemini_api_key = data.get("api_key", "")
                self.is_logged_in = True
                self.after(0, self.on_login_success)
            else:
                msg = data.get("message", "Sai thông tin đăng nhập")
                self.after(0, lambda: self.on_login_fail(msg))

        except Exception as e:
            error_msg = f"Lỗi: {str(e)}"
            self.after(0, lambda: self.on_login_fail(error_msg))

    def on_login_success(self):
        self.label_status.configure(text="Đăng nhập thành công!", text_color="#2CC985")
        
        # --- HIỂN THỊ THÔNG BÁO TỪ CHỐI TRÁCH NHIỆM (THEO YÊU CẦU CỦA BẠN) ---
        disclaimer = (
            "Đây là ứng dụng dùng để chuyển đổi file PDF sang file Word và Excel "
            "do IT P.CNTT Bệnh viện ĐKKV Cầu Ngang phát triển nhằm mục đích "
            "sử dụng lấy nội dung các văn bản cần thiết.\n\n"
            "Người dùng sử dụng sai mục đích và vi phạm pháp luật, P.CNTT "
            "hoàn toàn không chịu trách nhiệm!\n\n"
            "Cảm ơn anh/chị đã sử dụng ứng dụng."
        )
        messagebox.showinfo("Thông báo & Miễn trừ trách nhiệm", disclaimer)
        
        # Đóng cửa sổ sau khi bấm OK
        self.destroy()

    def on_login_fail(self, message):
        self.label_status.configure(text=message, text_color="red")
        self.btn_login.configure(state="normal", text="ĐĂNG NHẬP")