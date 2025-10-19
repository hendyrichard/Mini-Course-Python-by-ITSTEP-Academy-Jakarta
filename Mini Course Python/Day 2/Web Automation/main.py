# 1. Data harus berbentuk excel
# 2. Python berinteraksi dengan browser
# 3. Pergi ke alamat yang dituju
# 4. Handle elemen di dalam website
# 5. Automate input data secara berulang

import time
from openpyxl import load_workbook
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.common.exceptions import TimeoutException
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.support.ui import WebDriverWait

#interaksi dengan file excel
wb = load_workbook(filename="Day 2/Web Automation/data.xlsx")

sheetRange = wb["Sheet1"]

# Setup websriver
driver = webdriver.Chrome()

driver.get('https://demoqa.com/webtables')
driver.maximize_window()
driver.implicitly_wait(10)

#mulai looping
index = 2

while index <= len(sheetRange["A"]):
    first_name = sheetRange["A" + str(index)].value
    last_name = sheetRange["B" + str(index)].value
    email = sheetRange["C" + str(index)].value
    age = sheetRange["D" + str(index)].value
    salary = sheetRange["E" + str(index)].value
    department = sheetRange["F" + str(index)].value

  # Klik tombol "Add"
    add_btn = driver.find_element(By.ID, "addNewRecordButton")
    add_btn.click()

    try:
        # Tunggu form muncul
        WebDriverWait(driver, 10).until(
            EC.visibility_of_element_located((By.ID, "registration-form-modal"))
        )

        # Isi form
        driver.find_element(By.ID, "firstName").send_keys(first_name)
        driver.find_element(By.ID, "lastName").send_keys(last_name)
        driver.find_element(By.ID, "userEmail").send_keys(email)
        driver.find_element(By.ID, "age").send_keys(str(age))
        driver.find_element(By.ID, "salary").send_keys(str(salary))
        driver.find_element(By.ID, "department").send_keys(department)
        driver.find_element(By.ID, "submit").click()

        print(f"✅ Data ke-{index} ({first_name}) berhasil diinput.")

    except TimeoutException:
        print("⚠️ Website sedang error atau form tidak muncul.")

    time.sleep(1)
    index += 1

print("🎉 Semua data sudah terinput.")
wb.close()
driver.quit()



