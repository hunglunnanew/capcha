import time
import json
import requests
import os
from seleniumwire import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from webdriver_manager.chrome import ChromeDriverManager

# --- CẤU HÌNH ---
PASSWORD_CHUNG = "NCT@12a8"

def start_countdown_and_focus(driver, captcha_element, seconds):
    js_script = f"""
    arguments[0].focus();
    arguments[0].style.border = '3px solid #00ff00';
    
    var timerDiv = document.getElementById('timer-hud');
    if (!timerDiv) {{
        timerDiv = document.createElement('div');
        timerDiv.id = 'timer-hud';
        timerDiv.style.position = 'fixed';
        timerDiv.style.top = '20%';
        timerDiv.style.left = '50%';
        timerDiv.style.transform = 'translateX(-50%)';
        timerDiv.style.padding = '15px 30px';
        timerDiv.style.backgroundColor = 'rgba(0, 0, 0, 0.85)';
        timerDiv.style.color = '#ffffff';
        timerDiv.style.fontSize = '22px';
        timerDiv.style.zIndex = '10000';
        timerDiv.style.borderRadius = '12px';
        timerDiv.style.border = '2px solid #00ff00';
        document.body.appendChild(timerDiv);
    }}
    
    var timeLeft = {seconds};
    if (window.captchaInterval) clearInterval(window.captchaInterval);
    
    window.captchaInterval = setInterval(function() {{
        timerDiv.innerHTML = '<span style="color:#00ff00">NHẬP CAPTCHA</span><br>TỰ LOGIN SAU: ' + timeLeft + 's';
        timeLeft--;
        if (timeLeft < 0) {{
            clearInterval(window.captchaInterval);
            timerDiv.style.backgroundColor = 'red';
            timerDiv.innerHTML = 'ĐANG ĐĂNG NHẬP...';
        }}
    }}, 1000);
    """
    driver.execute_script(js_script, captcha_element)


def process_account(username, driver, is_first_account, index):
    try:
        # 👉 prefix số thứ tự
        file_prefix = str(index + 1)

        if is_first_account:
            driver.get("https://thisinh.thitotnghiepthpt.edu.vn/Account/Login")

        wait = WebDriverWait(driver, 15)

        input_user = wait.until(EC.element_to_be_clickable((By.CSS_SELECTOR, "input[formcontrolname='username']")))
        input_pass = driver.find_element(By.CSS_SELECTOR, "input[formcontrolname='password']")
        input_cap = driver.find_element(By.CSS_SELECTOR, "input[formcontrolname='captcha']")
        btn_login = driver.find_element(By.CSS_SELECTOR, "button.btnSubmit")

        # --- NHẬP TK/MK ---
        input_user.clear()
        input_user.send_keys(username)

        input_pass.clear()
        input_pass.send_keys(PASSWORD_CHUNG)

        input_cap.clear()

        time.sleep(0.5)

        print(f"👉 Nhập captcha cho: {username}")
        start_countdown_and_focus(driver, input_cap, 20)

        time.sleep(20)

        btn_login.click()

        # --- LẤY TOKEN ---
        token = None
        for _ in range(15):
            for request in driver.requests:
                if request.response and 'api/Account/SignIn' in request.url:
                    try:
                        resp_json = json.loads(request.response.body.decode('utf-8'))
                        token = (
                            resp_json.get('access_token') or
                            resp_json.get('token') or
                            resp_json.get('data', {}).get('token')
                        )
                    except:
                        continue
            if token:
                break
            time.sleep(1)

        if not token:
            print("❌ Không lấy được token")
            return

        headers = {
            "Authorization": f"Bearer {token}",
            "Referer": "https://thisinh.thitotnghiepthpt.edu.vn/",
            "Accept": "application/json, text/plain, */*"
        }

        # --- 1. LẤY PDK ---
        try:
            pdk_res = requests.get(
                "https://api-dangkythi.thisinh.thitotnghiepthpt.edu.vn/api/PhieuDangKy/GetPDKbyId",
                headers=headers
            )

            if pdk_res.status_code == 200:
                data = pdk_res.json()

                filename = f"{file_prefix}_PDK.json"
                with open(filename, "w", encoding="utf-8") as f:
                    json.dump(data, f, ensure_ascii=False, indent=4)

                print(f"📄 Lưu PDK: {filename}")
        except Exception as e:
            print("❌ Lỗi PDK:", e)

        # --- 2. LẤY HỌC BẠ ---
        for lop in [10, 11, 12]:
            try:
                url = f"https://api-dangkythi.thisinh.thitotnghiepthpt.edu.vn/api/TSHocBa/GetHocBa?lop={lop}"
                res = requests.get(url, headers=headers)

                if res.status_code == 200:
                    filename = f"{file_prefix}_HocBa_Lop{lop}.json"
                    with open(filename, "w", encoding="utf-8") as f:
                        json.dump(res.json(), f, ensure_ascii=False, indent=4)

                    print(f"📚 Lưu học bạ lớp {lop}: {filename}")
                else:
                    print(f"⚠️ Lỗi lớp {lop}: {res.status_code}")
            except Exception as e:
                print(f"❌ Lỗi học bạ lớp {lop}: {e}")

        # --- LOGOUT ---
        try:
            driver.execute_script("var el=document.getElementById('timer-hud'); if(el) el.remove();")

            dropdown = wait.until(EC.element_to_be_clickable((By.CSS_SELECTOR, "span[nztype='down']")))
            dropdown.click()

            time.sleep(1)

            logout_btn = wait.until(EC.element_to_be_clickable((By.XPATH, "//span[contains(text(),'Đăng xuất')]")))
            logout_btn.click()

            wait.until(EC.presence_of_element_located((By.CSS_SELECTOR, "input[formcontrolname='username']")))
        except:
            pass

    except Exception as e:
        print(f"❌ Lỗi account {username}: {e}")


def main():
    if not os.path.exists("tk.txt"):
        print("❌ Không có file tk.txt")
        return

    with open("tk.txt", "r") as f:
        danh_sach_tk = [line.strip() for line in f if line.strip()]

    driver = webdriver.Chrome(service=Service(ChromeDriverManager().install()))

    try:
        for index, tk in enumerate(danh_sach_tk):
            del driver.requests
            process_account(tk, driver, is_first_account=(index == 0), index=index)
    finally:
        driver.quit()


if __name__ == "__main__":
    main()