import customtkinter as ctk
import requests
import os
import sys
import time
from tkinter import messagebox
import urllib3
import subprocess

# Tắt cảnh báo SSL
urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

from login_ui import LoginApp, GAS_API_URL

ctk.set_appearance_mode("Dark")
ctk.set_default_color_theme("blue")

def download_file_from_google_drive(url, destination):
    """
    Hàm tải file thông minh:
    1. Tự xử lý xác nhận virus (cho file > 100MB)
    2. Tự xử lý redirect
    """
    def get_confirm_token(response):
        for key, value in response.cookies.items():
            if key.startswith('download_warning'):
                return value
        return None

    def save_response_content(response, destination):
        CHUNK_SIZE = 32768
        with open(destination, "wb") as f:
            for chunk in response.iter_content(CHUNK_SIZE):
                if chunk: 
                    f.write(chunk)

    session = requests.Session()
    session.verify = False # Bỏ qua SSL
    
    response = session.get(url, stream=True)
    token = get_confirm_token(response)

    if token:
        params = { 'confirm': token }
        # Tách ID từ URL nếu cần, hoặc Google tự handle qua cookie
        # Với dạng link uc?export=download&id=... thì requests thường tự xử lý nếu có cookie
        # Tuy nhiên, an toàn nhất là request lại với token
        if "id=" in url:
            file_id = url.split("id=")[1].split("&")[0]
            url = f"https://drive.google.com/uc?export=download&confirm={token}&id={file_id}"
            response = session.get(url, stream=True)
    
    save_response_content(response, destination)
    return True

def check_and_update():
    try:
        try:
            import converter_app
            current_version = getattr(converter_app, 'APP_VERSION', "0.0")
        except ImportError:
            current_version = "0.0"
            
        print(f"[System] Phiên bản hiện tại: {current_version}")
        print("[System] Đang kiểm tra cập nhật...")
        
        response = requests.get(GAS_API_URL, params={"action": "check_update"}, timeout=10, verify=False)
        data = response.json()

        if data.get("status") == "success":
            server_version = data.get("version", "0.0")
            download_link = data.get("link", "")

            if str(server_version) != str(current_version) and download_link:
                msg = f"Phát hiện bản mới ({server_version}). Cập nhật ngay?"
                if messagebox.askyesno("Cập nhật Hệ thống", msg):
                    print(f"[System] Đang tải bản cập nhật (File lớn)...")
                    
                    # Tải file mới (Dùng hàm chuyên dụng cho Drive)
                    temp_filename = "update_temp.exe" if getattr(sys, 'frozen', False) else "converter_app.py"
                    
                    try:
                        # Nếu là file EXE, dùng hàm tải Google Drive đặc biệt
                        if getattr(sys, 'frozen', False):
                            download_file_from_google_drive(download_link, temp_filename)
                        else:
                            # Code thường thì tải thẳng
                            r = requests.get(download_link, verify=False)
                            with open(temp_filename, 'wb') as f: f.write(r.content)
                    except Exception as e:
                        messagebox.showerror("Lỗi Tải", f"Không tải được file: {str(e)}")
                        return

                    # --- KIỂM TRA FILE TẢI VỀ (CHỐNG HỎNG FILE) ---
                    with open(temp_filename, 'rb') as f:
                        header = f.read(4) # Đọc 4 byte đầu
                    
                    # Nếu là EXE mà header không phải 'MZ' -> File lỗi (HTML/Text)
                    if getattr(sys, 'frozen', False) and not header.startswith(b'MZ'):
                        messagebox.showerror("Lỗi Cập Nhật", "File tải về bị lỗi (Có thể do link sai hoặc chưa vượt qua tường lửa).\nHủy cập nhật để bảo vệ ứng dụng.")
                        os.remove(temp_filename)
                        return
                    
                    # Nếu là code Python mà header là HTML -> Lỗi
                    if not getattr(sys, 'frozen', False) and (header.startswith(b'<!DO') or header.startswith(b'<htm')):
                         messagebox.showerror("Lỗi Code", "Link tải trả về trang Web thay vì Code.\nHủy cập nhật.")
                         os.remove(temp_filename)
                         return

                    # --- TIẾN HÀNH CẬP NHẬT ---
                    if getattr(sys, 'frozen', False):
                        # Cập nhật EXE
                        current_exe = sys.executable
                        exe_name = os.path.basename(current_exe)
                        batch_script = f"""
                        @echo off
                        echo Dang cap nhat... Vui long cho 5 giay...
                        timeout /t 3 /nobreak >nul
                        del "{exe_name}"
                        rename "{temp_filename}" "{exe_name}"
                        start "" "{exe_name}"
                        del "%~f0"
                        """
                        with open("update_installer.bat", "w") as bat: bat.write(batch_script)
                        messagebox.showinfo("Thành công", "Đã tải xong! Ứng dụng sẽ tự khởi động lại.")
                        subprocess.Popen("update_installer.bat", shell=True)
                        sys.exit(0)
                    else:
                        # Cập nhật Code
                        messagebox.showinfo("Thành công", "Đã cập nhật Code! Tự khởi động lại.")
                        python = sys.executable
                        os.execl(python, python, *sys.argv)
        
    except Exception as e:
        print(f"[System] Lỗi update (Bỏ qua): {e}")

def main():
    check_and_update()
    
    login_window = LoginApp()
    login_window.mainloop()

    if login_window.is_logged_in and login_window.gemini_api_key:
        if not getattr(sys, 'frozen', False):
            import importlib
            import converter_app
            importlib.reload(converter_app)
            
        from converter_app import UniversalConverterApp
        app = UniversalConverterApp(api_key=login_window.gemini_api_key)
        app.mainloop()
    else:
        sys.exit()

if __name__ == "__main__":
    main()