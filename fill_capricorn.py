# -*- coding: utf-8 -*-
"""
สคริปต์สำหรับวนลูปกรอกข้อมูลความเข้ากันของราศี (Compatibility) จากไฟล์ Excel
และอัปโหลดไฟล์เสียงที่เกี่ยวข้อง (TH/EN) ไปยังเว็บไซต์โดยอัตโนมัติ

เวอร์ชัน: แก้ไขล่าสุดและสมบูรณ์

ลำดับการทำงาน:
 1) ติดตั้ง library ที่จำเป็น: pip install selenium webdriver-manager pandas openpyxl
 2) อ่านข้อมูลจากไฟล์ zodiac_compatibility.xlsx
 3) ล็อกอินเข้าสู่ระบบ (เพียงครั้งเดียว)
 4) วนลูปตามข้อมูลใน Excel ทีละแถว:
    a) สร้าง URL และ Path ไฟล์เสียงของราศีคู่นั้นๆ
    b) ตรวจสอบว่ามีไฟล์เสียงอยู่จริงหรือไม่
    c) เข้าหน้าแก้ไขของราศีคู่นั้น
    d) กรอกข้อมูล TH + อัปโหลดเสียง TH
    e) สลับไปแท็บ English → กรอกข้อมูล EN + อัปโหลดเสียง EN
    f) กดบันทึก (จัดการ Alert/SweetAlert อัตโนมัติ)
    g) รอจนกว่าจะกลับมาที่หน้ารายการ แล้วเริ่มทำรายการถัดไป
 5) เมื่อทำครบทุกแถวใน Excel สคริปต์จะปิดตัวเองลง
"""

import os
import time
import pandas as pd
from selenium import webdriver
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import TimeoutException, UnexpectedAlertPresentException
from webdriver_manager.chrome import ChromeDriverManager

# ---------- ค่าคงที่และการตั้งค่า (กรุณาตรวจสอบและแก้ไขให้ถูกต้อง) ----------

# URL สำหรับล็อกอินและหน้า Dashboard
LOGIN_URL = "https://apps.mysticoracle.app/login"
BASE_EDIT_URL = "https://apps.mysticoracle.app/compatibility/edit" # ไม่ต้องใส่ /id ต่อท้าย
SUCCESS_REDIRECT_URL_PART = "/compatibility" # ส่วนของ URL ที่จะเจอหลังกดบันทึกสำเร็จ

# ข้อมูลล็อกอิน
USERNAME = "admin"
PASSWORD = "admin123"

# ที่อยู่ของไฟล์ Excel และโฟลเดอร์ไฟล์เสียง
# **สำคัญ:** แก้ Path ให้เป็นที่อยู่ไฟล์ในเครื่องของคุณ
EXCEL_FILE_PATH = r"C:\Python\fill_capricorn\zodiac_compatibility.xlsx"
AUDIO_BASE_PATH = r"C:\Users\thinkclusive_A01\Downloads\ราศีคู่ราศี\Match_Zodiac"

# -----------------------------------------------------------------

def process_compatibility_entry(driver, wait, entry_data):
    """
    ฟังก์ชันสำหรับจัดการกรอกข้อมูล 1 รายการ (1 แถวจาก Excel)
    (ปรับปรุงให้รองรับกรณีที่บันทึกข้อมูลซ้ำ)
    """
    entry_id = entry_data['id']
    topic = entry_data['หัวข้อ']
    desc_th = entry_data['เนื้อหาไทย']
    desc_en = entry_data['เนื้อหาภาษาอังกฤษ']

    edit_url = f"{BASE_EDIT_URL}/{entry_id}"

    # ... (ส่วนของการสร้าง Path และตรวจสอบไฟล์ยังคงเหมือนเดิม) ...
    try:
        zodiac1 = topic.split('_')[0]
        audio_filename = f"{topic}.mp3"
        audio_th_path = os.path.join(AUDIO_BASE_PATH, zodiac1, "TH", audio_filename)
        audio_en_path = os.path.join(AUDIO_BASE_PATH, zodiac1, "EN", audio_filename)
    except Exception as e:
        print(f"⚠️  [ID: {entry_id}] ข้าม: ไม่สามารถสร้าง Path ได้จากหัวข้อ '{topic}'. Error: {e}")
        return

    if not os.path.isfile(audio_th_path):
        print(f"⚠️  [ID: {entry_id}] ข้าม: ไม่พบไฟล์เสียงภาษาไทยที่ -> {audio_th_path}")
        return
    if not os.path.isfile(audio_en_path):
        print(f"⚠️  [ID: {entry_id}] ข้าม: ไม่พบไฟล์เสียงภาษาอังกฤษที่ -> {audio_en_path}")
        return

    print(f"\n▶️  กำลังประมวลผล ID: {entry_id} ({topic})")

    try:
        driver.get(edit_url)

        # ... (ส่วนของการกรอกข้อมูลและอัปโหลดเหมือนเดิม) ...
        print("   - กรอกข้อมูลภาษาไทย...")
        th_area = wait.until(EC.visibility_of_element_located((By.ID, "description_th")))
        th_area.clear()
        th_area.send_keys(str(desc_th))

        th_audio_input = driver.find_element(By.ID, "description_audio_th")
        driver.execute_script("arguments[0].style.display = 'block';", th_audio_input)
        th_audio_input.send_keys(audio_th_path)
        print("   - อัปโหลดเสียงไทยสำเร็จ")

        print("   - สลับไปแท็บภาษาอังกฤษ...")
        en_tab = driver.find_element(By.ID, "english-tab")
        driver.execute_script("arguments[0].scrollIntoView({block:'center'});", en_tab)
        driver.execute_script("arguments[0].click();", en_tab)

        print("   - กรอกข้อมูลภาษาอังกฤษ...")
        en_area = wait.until(EC.visibility_of_element_located((By.ID, "description_en")))
        en_area.clear()
        en_area.send_keys(str(desc_en))

        en_audio_input = driver.find_element(By.ID, "description_audio_en")
        driver.execute_script("arguments[0].style.display = 'block';", en_audio_input)
        en_audio_input.send_keys(audio_en_path)
        print("   - อัปโหลดเสียงอังกฤษสำเร็จ")

        print("   - กำลังบันทึก...")
        save_btn = driver.find_element(By.CSS_SELECTOR, "button.btn.btn-primary-custom")
        driver.execute_script("arguments[0].scrollIntoView({block:'center'});", save_btn)
        driver.execute_script("arguments[0].click();", save_btn)

        # จัดการ Pop-up ยืนยัน (ถ้ามี)
        try:
            confirm_btn = WebDriverWait(driver, 5).until(EC.element_to_be_clickable(
                (By.CSS_SELECTOR, "button.swal-button--confirm, button.swal-button.swal-button--confirm")))
            driver.execute_script("arguments[0].click();", confirm_btn)
            print("   - ยืนยันผ่าน SweetAlert")
        except TimeoutException:
            try:
                WebDriverWait(driver, 2).until(EC.alert_is_present())
                driver.switch_to.alert.accept()
                print("   - ยืนยันผ่าน Alert มาตรฐาน")
            except TimeoutException:
                print("   - ไม่พบ Pop-up ยืนยัน (อาจเป็นข้อมูลซ้ำ หรือบันทึกอัตโนมัติ)")

        # ===== ส่วนที่แก้ไขและเพิ่มเติม =====
        # รอสักครู่เพื่อให้หน้าเว็บมีเวลาตอบสนอง
        time.sleep(2) 

        # ตรวจสอบว่ายังอยู่ที่หน้าแก้ไขหรือไม่ ถ้าใช่ แสดงว่าบันทึกไม่สำเร็จ
        if "/edit/" in driver.current_url:
            print(f"ℹ️  [ID: {entry_id}] บันทึกไม่สำเร็จ อาจเป็นเพราะข้อมูลซ้ำในระบบ ข้ามไปรายการถัดไป")
            return # ออกจากฟังก์ชันและไปทำรายการถัดไป

        # ถ้ารอดมาได้ แสดงว่าน่าจะ redirect แล้ว ให้รอจนชัวร์
        wait.until(EC.url_contains(SUCCESS_REDIRECT_URL_PART))
        print(f"✅  [ID: {entry_id}] บันทึกข้อมูลสำเร็จ!")
        # ================================

    except Exception as e:
        print(f"❌  [ID: {entry_id}] เกิดข้อผิดพลาดไม่คาดคิด: {e}")

def main():
    """
    ฟังก์ชันหลักในการทำงาน
    """
    # --- 1. อ่านข้อมูลจาก Excel ---
    try:
        df = pd.read_excel(EXCEL_FILE_PATH)
        # แปลงค่า NaN (ช่องว่างใน Excel) เป็นสตริงว่าง '' เพื่อป้องกัน Error
        df = df.fillna('')
        print(f"พบข้อมูล {len(df)} รายการในไฟล์ Excel")
    except FileNotFoundError:
        print(f"CRITICAL ERROR: ไม่พบไฟล์ Excel ที่ '{EXCEL_FILE_PATH}'")
        return
    except Exception as e:
        print(f"CRITICAL ERROR: ไม่สามารถอ่านไฟล์ Excel ได้: {e}")
        return

    # --- 2. ตั้งค่า Selenium Webdriver ---
    opts = Options()
    # opts.add_argument("--headless")  # เอาคอมเมนต์ออก (#) ถ้าไม่ต้องการให้เห็นหน้าจอ Chrome
    opts.add_argument("--disable-gpu")
    opts.add_argument("--start-maximized")
    opts.add_experimental_option('excludeSwitches', ['enable-logging'])

    driver = webdriver.Chrome(
        service=Service(ChromeDriverManager().install()),
        options=opts
    )
    wait = WebDriverWait(driver, 15)

    try:
        # --- 3. ล็อกอินเข้าสู่ระบบ ---
        print("กำลังล็อกอินเข้าสู่ระบบ...")
        driver.get(LOGIN_URL)
        wait.until(EC.visibility_of_element_located((By.NAME, "username"))).send_keys(USERNAME)
        driver.find_element(By.NAME, "password").send_keys(PASSWORD)
        driver.find_element(By.CSS_SELECTOR, "button[type='submit']").click()
        wait.until(EC.url_contains("/dashboard"))
        print("ล็อกอินสำเร็จ!")

        # --- 4. วนลูปข้อมูลจาก DataFrame เพื่อประมวลผลทีละรายการ ---
        for index, row in df.iterrows():
            process_compatibility_entry(driver, wait, row)
            time.sleep(1) # พักเล็กน้อยระหว่างแต่ละรายการ เพื่อลดโอกาสเกิดปัญหา

    finally:
        print("\n--- สคริปต์ทำงานเสร็จสิ้น ---")
        driver.quit()


if __name__ == "__main__":
    # ตรวจสอบว่าไฟล์ Excel มีอยู่จริงก่อนเริ่มทำงาน
    if not os.path.isfile(EXCEL_FILE_PATH):
         print(f"FATAL: ไม่สามารถเริ่มทำงานได้ เพราะไม่พบไฟล์ Excel ที่: {EXCEL_FILE_PATH}")
    else:
        main()