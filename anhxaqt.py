import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext
import pandas as pd
import threading
import time
import sys
from datetime import datetime

# --- Selenium ---
from selenium import webdriver
from selenium.webdriver.chrome.service import Service
from webdriver_manager.chrome import ChromeDriverManager
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.support.ui import WebDriverWait, Select
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import TimeoutException, NoSuchElementException

# --- HÀM CHỜ JQUERY (Code cũ của bạn) ---
def wait_query_done(driver, timeout=60, ajax_wait=5):
    """Chờ cho đến khi jQuery và AJAX xử lý xong"""
    end_time = time.time() + timeout
    try:
        # Chờ jQuery được load
        WebDriverWait(driver, 5).until(lambda d: d.execute_script("return window.jQuery !== undefined;"))
    except Exception:
        return

    # Phase 1: Chờ xem có ajax nào bắt đầu chạy không
    phase1_end = time.time() + ajax_wait
    saw_ajax = False
    while time.time() < phase1_end:
        try:
            active = driver.execute_script("return jQuery.active;")
            if active > 0:
                saw_ajax = True
                break
        except Exception:
            break
        time.sleep(0.1)

    if not saw_ajax:
        return

    # Phase 2: Nếu có ajax chạy, chờ cho đến khi nó về 0
    while time.time() < end_time:
        try:
            active = driver.execute_script("return jQuery.active;")
            if active == 0:
                return
        except Exception:
            return
        time.sleep(0.1)

# --- CLASS GIAO DIỆN CHÍNH ---
class AutomationApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Auto Ánh Xạ Quy Trình - Chế độ mạng chậm")
        self.root.geometry("650x700")

        # --- GIAO DIỆN ---
        # 1. Base URL
        tk.Label(root, text="Chọn trang web (Base URL):").pack(pady=5)
        self.url_var = tk.StringVar()
        self.cb_url = ttk.Combobox(root, textvariable=self.url_var, width=60)
        self.cb_url['values'] = [
            "https://dla.mplis.gov.vn/dc/ketnoimotcua/anhxaquytrinh",
            "https://phy.mplis.gov.vn/dc/ketnoimotcua/anhxaquytrinh"
        ]
        self.cb_url.current(0)
        self.cb_url.pack()

        # 2. Username
        tk.Label(root, text="Tên đăng nhập:").pack(pady=5)
        self.user_entry = tk.Entry(root, width=60)
        self.user_entry.insert(0, "")
        self.user_entry.pack()

        # 3. Password
        tk.Label(root, text="Mật khẩu:").pack(pady=5)
        self.pass_entry = tk.Entry(root, show="*", width=60)
        self.pass_entry.insert(0, "")
        self.pass_entry.pack()

        # 4. Chọn File Excel
        tk.Label(root, text="File Excel dữ liệu:").pack(pady=5)
        frame_file = tk.Frame(root)
        frame_file.pack()
        self.file_path_var = tk.StringVar()
        tk.Entry(frame_file, textvariable=self.file_path_var, width=45).pack(side=tk.LEFT)
        tk.Button(frame_file, text="Chọn file...", command=self.browse_file).pack(side=tk.LEFT, padx=5)

        # 5. Nút chạy
        tk.Button(root, text="▶ BẮT ĐẦU CHẠY", bg="#007bff", fg="white", font=("Arial", 12, "bold"), command=self.start_thread).pack(pady=20)

        # 6. Log
        self.log_area = scrolledtext.ScrolledText(root, height=20, state='normal')
        self.log_area.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)

        self.driver = None

    def log(self, msg):
        timestamp = datetime.now().strftime("%H:%M:%S")
        self.log_area.insert(tk.END, f"[{timestamp}] {msg}\n")
        self.log_area.see(tk.END)

    def browse_file(self):
        filename = filedialog.askopenfilename(filetypes=[("Excel files", "*.xlsx;*.xls")])
        if filename: self.file_path_var.set(filename)

    def start_thread(self):
        if not self.file_path_var.get():
            messagebox.showerror("Lỗi", "Chưa chọn file Excel!")
            return
        # Chạy trong luồng riêng để không đơ giao diện
        threading.Thread(target=self.run_automation, daemon=True).start()

    def run_automation(self):
        base_url = self.url_var.get()
        username = self.user_entry.get()
        password = self.pass_entry.get()
        excel_path = self.file_path_var.get()
        
        try:
            # Đọc Excel
            df = pd.read_excel(excel_path)
            # Chuẩn hóa tên cột về chữ thường để tránh lỗi
            df.columns = [c.lower().strip() for c in df.columns]
            
            required_cols = ["key ánh xạ", "tên quy trình", "ghi chú"]
            if not all(col in df.columns for col in required_cols):
                self.log("LỖI: File Excel thiếu cột. Cần có: 'key ánh xạ', 'tên quy trình', 'ghi chú'")
                return
        except Exception as e:
            self.log(f"Lỗi đọc file Excel: {e}")
            return

        self.log("🚀 Đang khởi động Chrome...")
        options = Options()
        options.add_argument("--start-maximized")
        # options.add_argument("--headless") # Bỏ comment nếu muốn chạy ẩn
        
        self.driver = webdriver.Chrome(service=Service(ChromeDriverManager().install()), options=options)
        
        # Tăng thời gian timeout mặc định lên 40s vì mạng chậm
        wait = WebDriverWait(self.driver, 40) 

        try:
            # --- ĐĂNG NHẬP ---
            self.driver.get(base_url)
            self.log(f"Đang truy cập: {base_url}")
            
            wait.until(EC.presence_of_element_located((By.NAME, "username"))).send_keys(username)
            self.driver.find_element(By.NAME, "password").send_keys(password)
            self.driver.find_element(By.NAME, "password").send_keys(Keys.ENTER)
            
            # --- CHỜ XÁC NHẬN THỦ CÔNG (NHƯ CODE CŨ) ---
            self.log("⏳ Đang chờ bạn xác nhận đăng nhập...")
            messagebox.showinfo("Xác nhận thủ công", 
                                "Tool đang tạm dừng.\n\nHãy đợi web load xong hoàn toàn (hoặc nhập Captcha).\nSau khi vào được Dashboard chính, hãy bấm OK để bắt đầu.")
            
            self.log("Đã xác nhận. Bắt đầu xử lý danh sách...")

            # --- DUYỆT EXCEL ---
            for index, row in df.iterrows():
                key_anh_xa = str(row["key ánh xạ"]).strip()
                ten_quy_trinh = str(row["tên quy trình"]).strip()
                
                # Bỏ qua dòng trống hoặc dòng đã xong
                if key_anh_xa == "nan" or (pd.notna(row["ghi chú"]) and str(row["ghi chú"]).lower() in ["ok", "done", "thành công"]):
                    continue

                self.log(f"▶ [{index+2}] Đang xử lý: {key_anh_xa}")

                try:
                    # 1. Bấm nút Thêm
                    # Chờ loading cũ (nếu có) biến mất trước khi bấm
                    wait.until(EC.invisibility_of_element_located((By.CLASS_NAME, "loading-mask"))) 
                    
                    btn_them = wait.until(EC.element_to_be_clickable((By.CSS_SELECTOR, "#btnThemAnhXaQuyTrinh")))
                    self.driver.execute_script("arguments[0].click();", btn_them)
                    
                    # 2. Chờ Modal hiện ra
                    wait.until(EC.visibility_of_element_located((By.CSS_SELECTOR, '[id^="mdlChiTietAnhXaQuyTrinh-"]')))
                    time.sleep(1) # Chờ animation modal chạy xong

                    # 3. Xử lý Select2 (Key Ánh Xạ)
                    select2_container = wait.until(EC.element_to_be_clickable((By.CSS_SELECTOR, "#select2-ddlQuyTrinhMotCua-container")))
                    select2_container.click()
                    
                    search_box = wait.until(EC.visibility_of_element_located((By.CSS_SELECTOR, "input.select2-search__field")))
                    search_box.clear()
                    search_box.send_keys(key_anh_xa)
                    time.sleep(1.5) # Mạng chậm nên sleep lâu hơn chút để gợi ý hiện ra

                    # Chọn kết quả đầu tiên
                    first_option = wait.until(EC.element_to_be_clickable((By.CSS_SELECTOR, "#select2-ddlQuyTrinhMotCua-results li.select2-results__option")))
                    first_option.click()

                    # 4. Xử lý Select thường (Tên Quy Trình)
                    # Dùng XPath chứa text để tìm chính xác option cần chọn (như đã bàn ở trên) cho chắc chắn
                    ddl_dongbo = self.driver.find_element(By.ID, "ddlQuyTrinhDongBo")
                    select_obj = Select(ddl_dongbo)
                    
                    try:
                        select_obj.select_by_visible_text(ten_quy_trinh)
                    except NoSuchElementException:
                        # Nếu không tìm thấy chính xác, thử tìm gần đúng
                         raise Exception(f"Không tìm thấy quy trình: {ten_quy_trinh}")

                    # 5. Lưu và CHỜ JQUERY
                    btn_luu = wait.until(EC.element_to_be_clickable((By.CSS_SELECTOR, "#btnLuuAnhXaQuyTrinh")))
                    btn_luu.click()
                    
                    self.log("Đang lưu dữ liệu...")
                    # --- GỌI HÀM CHỜ NHƯ YÊU CẦU ---
                    wait_query_done(self.driver, timeout=60, ajax_wait=5) 

                    # Cập nhật trạng thái thành công
                    df.at[index, "ghi chú"] = "Thành công"
                    self.log(f"✔ Xong dòng {index+2}")

                except Exception as e:
                    err_msg = str(e).split('\n')[0][:100]
                    self.log(f"❌ Lỗi dòng {index+2}: {err_msg}")
                    df.at[index, "ghi chú"] = f"Lỗi: {err_msg}"
                    
                    # Xử lý phục hồi lỗi (Đóng modal để chạy dòng tiếp)
                    try:
                        close_btn = self.driver.find_element(By.CSS_SELECTOR, "button.close[data-dismiss='modal']")
                        close_btn.click()
                        time.sleep(2)
                    except:
                        self.log("Không đóng được modal, refresh lại trang...")
                        self.driver.refresh()
                        time.sleep(5)

                # Lưu Excel liên tục
                df.to_excel(excel_path, index=False)

            self.log("🏁 HOÀN THÀNH TOÀN BỘ DANH SÁCH!")
            messagebox.showinfo("Thông báo", "Đã chạy xong danh sách!")

        except Exception as e:
            self.log(f"Lỗi hệ thống: {e}")
            messagebox.showerror("Lỗi Fatal", str(e))
        finally:
            if self.driver:
                self.driver.quit()

# --- CHẠY APP ---
if __name__ == "__main__":
    root = tk.Tk()
    app = AutomationApp(root)
    root.mainloop()