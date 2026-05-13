from selenium import webdriver
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from openpyxl import Workbook, load_workbook
import os
import time
from datetime import datetime

# ------------------------------------- CHROME SETUP -------------------------------------
options = Options()
options.add_experimental_option("debuggerAddress", "localhost:9222")

driver = webdriver.Chrome(
    service=Service("chromedriver.exe"),
    options=options
)

# ------------------------------------- OUTPUT EXCEL -------------------------------------
output_file = "output.xlsx"

wb_out = Workbook()
sheet_out = wb_out.active
sheet_out.append(["Registration No", "Dealership name", "Date", "KMs Run"])

# ------------------------------------- HELPER -------------------------------------
def safe_send_keys_by_name(locator, value):
    element = WebDriverWait(driver, 10).until(
        EC.element_to_be_clickable((By.NAME, locator))
    )
    element.clear()
    element.send_keys(value)
    time.sleep(0.5)

def get_first_row_signature():
    """Used to detect table refresh"""
    rows = driver.find_elements(By.CSS_SELECTOR, "datatable-body-row")
    if not rows:
        return None
    try:
        return rows[0].text.strip()
    except:
        return None

def go_to_last_page():
    """
    Checks if the 'go to last page' button exists and is clickable.
    If yes, clicks it and waits for the table to update.
    Returns True if it navigated to last page, False if no pagination exists.
    """
    try:
        # Find the last-page button by its aria-label
        last_page_btn = driver.find_elements(
            By.CSS_SELECTOR, "a[aria-label='go to last page']"
        )

        # Button exists in DOM but may be hidden or disabled when table fits one page
        if not last_page_btn:
            print("   ↳ No pagination button found (single page table)")
            return False

        btn = last_page_btn[0]

        # Check visibility — the site hides the button when not needed
        if not btn.is_displayed():
            print("   ↳ Pagination button hidden (single page table)")
            return False

        # Some implementations disable the button when already on last page
        parent_li = btn.find_element(By.XPATH, "..")  # parent <li>
        if "disabled" in parent_li.get_attribute("class"):
            print("   ↳ Already on last page (button disabled)")
            return False

        # Capture current table state before clicking
        old_signature = get_first_row_signature()

        # Click using JS to avoid interception issues
        driver.execute_script("arguments[0].click();", btn)
        print("   ↳ Clicked 'go to last page' button, waiting for table to update...")

        # Wait until the table actually changes
        WebDriverWait(driver, 15).until(
            lambda d: get_first_row_signature() != old_signature
        )

        time.sleep(0.8)  # Small buffer for full render
        print("   ↳ Table updated to last page ✅")
        return True

    except Exception as e:
        print(f"   ↳ Pagination check error: {e}")
        return False

def extract_latest_row_data():
    """
    Reads all visible rows and returns the one with the latest date.
    """
    rows = driver.find_elements(By.CSS_SELECTOR, "datatable-body-row")

    latest_date = None
    latest_data = None

    for r in rows:
        try:
            cells = r.find_elements(By.CSS_SELECTOR, "datatable-body-cell")

            if len(cells) < 10:
                continue

            date_text = cells[5].text.strip() or cells[5].get_attribute("title")
            if not date_text:
                continue

            row_date = datetime.strptime(date_text, "%d/%m/%Y")

            if latest_date is None or row_date > latest_date:
                latest_date = row_date
                values = [c.text.strip() or c.get_attribute("title") for c in cells]
                latest_data = values

        except:
            continue

    return latest_data

# ------------------------------------- PAGE CHECK -------------------------------------
WebDriverWait(driver, 20).until(
    EC.url_contains("/vehicleservicehistory")
)

print(f"On Page: {driver.title}")

# ------------------------------------- INPUT -------------------------------------
wb = load_workbook("input.xlsx")
sheet = wb.active

# ------------------------------------- MAIN LOOP -------------------------------------
for row in sheet.iter_rows(min_row=2, values_only=True):

    reg_no = row[0]
    if not reg_no:
        continue

    print(f"\n⏳ Processing: {reg_no}")

    try:
        # ---------------- ENTER INPUT ----------------
        safe_send_keys_by_name("regNo", reg_no)

        # ---------------- CAPTURE OLD STATE ----------------
        old_signature = get_first_row_signature()

        # ---------------- CLICK SEARCH ----------------
        search_btn = WebDriverWait(driver, 10).until(
            EC.element_to_be_clickable((By.XPATH, "//button[.//span[text()='Search']]"))
        )
        driver.execute_script("arguments[0].click();", search_btn)

        # ---------------- WAIT FOR TABLE CHANGE ----------------
        WebDriverWait(driver, 20).until(
            lambda d: get_first_row_signature() != old_signature
        )

        time.sleep(1)

        # ---------------- CHECK TOAST ----------------
        no_data = False
        toast = driver.find_elements(By.CLASS_NAME, "toast-message")
        if toast and "No service history" in toast[0].text:
            no_data = True

        dealership_name = ""
        date = ""
        kms = ""

        if not no_data:

            # ---------------- GO TO LAST PAGE IF PAGINATED ----------------
            go_to_last_page()  # Safe to call always — handles single-page tables too

            # ---------------- EXTRACT DATA FROM CURRENT (LAST) PAGE ----------------
            latest_data = extract_latest_row_data()

            if latest_data:
                dealership_name = latest_data[1]
                date = latest_data[5]
                kms = latest_data[9]

        # ---------------- WRITE ----------------
        sheet_out.append([reg_no, dealership_name, date, kms])
        print(f"✅ Done")

    except Exception as e:
        print(f"❌ Error for {reg_no}: {e}")
        sheet_out.append([reg_no, "", ""])

# ------------------------------------- SAVE -------------------------------------
wb_out.save(output_file)
print("\n🎉 All data successfully written into output Excel sheet.")
time.sleep(10)