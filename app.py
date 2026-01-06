# coding: utf-8
from asyncio.log import logger
from tkinter import messagebox
import time, traceback, threading, sys, os
from datetime import datetime

# ---- Selenium ----
from selenium import webdriver
from selenium.webdriver.chrome.service import Service
from webdriver_manager.chrome import ChromeDriverManager
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.support.ui import WebDriverWait, Select
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import \
    TimeoutException, NoSuchElementException, ElementClickInterceptedException


def wait_query_done(driver, timeout=30, ajax_wait=5):
    end_time = time.time() + timeout
    try:
        WebDriverWait(driver, 5).until(
            lambda d: d.execute_script("return window.jQuery !== undefined;")
        )
    except Exception:
        return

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

    while time.time() < end_time:
        try:
            active = driver.execute_script("return jQuery.active;")
            if active == 0:
                return
        except Exception:
            return
        time.sleep(0.1)
        # ----------------- PARAMS -----------------
params = {
    'base_url': 'https://dla.mplis.gov.vn/dc/ketnoimotcua/anhxaquytrinh',
    'username': 'dla.trungpd',
    'password': 'Admin@k11',
}

KEY = "1.013950.H15_693774f7033d265b54504843"
NAME = "XA.A.6. Chuyển hình thức giao đất, cho thuê đất"

# --- Selenium Start ---
print("🚀 Khởi động Chrome…")
options = Options()
options.add_argument("--start-maximized")
options.add_experimental_option("detach", True)
driver = webdriver.Chrome(service=Service(ChromeDriverManager().install()), options=options)
wait = WebDriverWait(driver, 20)

driver.get(params['base_url'])
print(f"🌐 Mở trang: {params['base_url']}")

wait.until(EC.presence_of_element_located((By.NAME, "username"))).send_keys(params['username'])
driver.find_element(By.NAME, "password").send_keys(params['password'])
driver.find_element(By.NAME, "password").send_keys(Keys.ENTER)
print("🔐 Đang đăng nhập...")
messagebox.showinfo("Xác minh", "Nếu có xác minh thủ công (captcha), hãy hoàn tất trên trình duyệt rồi bấm OK.")

WebDriverWait(driver, 10)
driver.find_element(By.CSS_SELECTOR, "#btnThemAnhXaQuyTrinh").click()
# Chờ modal xuất hiện
modal = wait.until(
    EC.visibility_of_element_located(
        (By.CSS_SELECTOR, '[id^="mdlChiTietAnhXaQuyTrinh-"]')
    )
)
print("Modal đã xuất hiện:", modal.get_attribute("id"))

# mở dropdown trước
select2_container = wait.until(
    EC.element_to_be_clickable(
        (By.CSS_SELECTOR, "#select2-ddlQuyTrinhMotCua-container")
    )
)

select2_container.click()
# đảm bảo dropdown đã được mở trước khi tìm textbox
search_box = wait.until(
    EC.visibility_of_element_located(
        (By.CSS_SELECTOR, "input.select2-search__field")
    )
)

search_box.clear()
search_box.send_keys(KEY)

print("Đã nhập key vào ô tìm kiếm Select2")

first_option = wait.until(
    EC.element_to_be_clickable((
        By.CSS_SELECTOR,
        "#select2-ddlQuyTrinhMotCua-results li.select2-results__option"
    ))
)

select_text = first_option.click()
print("Đã chọn phần tử đầu tiên trong kết quả tìm kiếm Select2")

# Tìm phần tử
element = driver.find_element(By.CSS_SELECTOR, "#ddlQuyTrinhDongBo")
# Nếu muốn chọn giá trị trong đó
dropdown = Select(element)
dropdown.select_by_visible_text(NAME)

wait = WebDriverWait(driver, 10)

btn_luu = wait.until(
    EC.element_to_be_clickable(
        (By.CSS_SELECTOR, "#btnLuuAnhXaQuyTrinh")
    )
)

btn_luu.click()
wait_query_done(driver, timeout=30, ajax_wait=5)
print("Đã nhấn nút Lưu ánh xạ quy trình")

input("Nhấn Enter để kết thúc...")
driver.quit()
