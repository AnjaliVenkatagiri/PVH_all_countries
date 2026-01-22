import math
import traceback
from datetime import datetime
import warnings
from tkinter import filedialog
import pandas as pd
from selenium.webdriver.support.select import Select
from seleniumwire import webdriver as wire_webdriver
from selenium import webdriver as selenium_webdriver
from selenium.common import NoSuchElementException
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as ec
from selenium.webdriver import ChromeOptions as Options, ActionChains
from selenium.webdriver import ChromeService as Service
import time
import requests
from seleniumwire.thirdparty.mitmproxy.types import Path
import tkinter as tk
import win32com.client as win32
from sheetfu import SpreadsheetApp, Table
from decimal import Decimal, ROUND_DOWN

warnings.filterwarnings("ignore", message="wmf image format is not supported", category=UserWarning)


#
def add_data(data):
    print(data)
    sa = SpreadsheetApp('botsservers-ae58bde0b9a5.json')
    spreadsheet = sa.open_by_id('1DUALWUvuJY89FPyjxzTv_6vj66wohceTChELc7Z7Zn8')
    sheet = spreadsheet.get_sheet_by_name('PVH(All Countries)U-12')
    data_range = sheet.get_data_range()
    if "Date" in data and data["Date"] is not None:
        # Convert date to a string in the format YYYY-MM-DD
        data["Date"] = data["Date/Time"].strftime('%d-%m-%Y %H:%M:%S')

    # print(data)
    table = Table(data_range)
    table.add_one(data)
    table.commit()


# def normalize_ci(ci):
#     ci = str(ci).strip()
#     if ci.endswith(".0"):
#         ci = ci[:-2]
#     return ci


def scrape_invoice_number(ci_number, user, passw):
    service = Service()
    options = Options()
    # options.add_argument("--headless")
    # options.add_argument("--no-sandbox")
    # options.add_argument("--window-size=1280,720")
    # options.add_argument("--disable-gpu")
    options.add_experimental_option('detach', True)
    driver = selenium_webdriver.Chrome(service=service, options=options)
    wait = WebDriverWait(driver, 10)
    try:
        driver.get("http://intranetn.shahi.co.in:8080/ShahiExportIntranet/login")
        time.sleep(5)
        username = wait.until(ec.presence_of_element_located((By.NAME, 'username')))
        username.send_keys(user)
        password = driver.find_element(By.NAME, "password")
        password.send_keys(passw)
        driver.find_element(By.CSS_SELECTOR, 'body > app-root > app-login > div.login > div > form > div > div > div.col-lg-5.cstmLogin > div > div:nth-child(1) > button').click()
        time.sleep(5)
        handles = [driver.current_window_handle]
        # driver.execute_script(
        #     "javascript:openMenuPage('null' , 'LG - Shahi Logistics Pre Shipment' , '10360' , 'F' , 'Applications'  );")
        menu_icon = WebDriverWait(driver, 10).until(
            ec.element_to_be_clickable((
                By.XPATH, "//mat-icon[normalize-space()='menu']"
            ))
        )
        menu_icon.click()
        time.sleep(1)
        menu_div = WebDriverWait(driver, 10).until(
            ec.visibility_of_element_located((
                By.XPATH,
                "//div[contains(@class,'menuListHover')][.//p[normalize-space()='Menu']]"
            ))
        )

        ActionChains(driver).move_to_element(menu_div).perform()
        time.sleep(1)
        # driver.execute_script(
        #     f"javascript:openAccessPage('http://f1pla-production02.shahi.co.in:8080/ShahiLogisticsDiv/shahiwebpages/MvxExp/PRE/division.action?appName=LGPRE' , 'Logistic Logistics Pre Shipment    -  (Division)' , '12828' , 'R' , '{user}', 'N', '50015135', 'N'); ")
        # 3️⃣ Hover on Applications
        applications_hover = wait.until(
            ec.visibility_of_element_located((
                By.XPATH, "//a[normalize-space()='Applications']"
            ))
        )
        ActionChains(driver).move_to_element(applications_hover).perform()

        # 4️⃣ Click LG - Shahi Logistics Pre Shipment
        lg_app = wait.until(
            ec.element_to_be_clickable((
                By.XPATH,
                "//span[contains(normalize-space(),'LG - Shahi Logistics Pre Shipment')]"
            ))
        )
        lg_app.click()
        time.sleep(2)
        division_link = wait.until(
            ec.element_to_be_clickable((
                By.XPATH,
                "//a[span[contains(normalize-space(),'Logistic Logistics Pre Shipment') and contains(normalize-space(),'(Division)')]]"
            ))
        )
        division_link.click()
        time.sleep(2)
        for i in driver.window_handles:
            if i not in handles:
                driver.switch_to.window(i)
                break
        time.sleep(5)
        spans = driver.find_elements(By.TAG_NAME, "span")
        for i in spans:
            if ci_number.startswith("10") and "100" in i.get_attribute("innerText"):
                i.click()
                break
            elif ci_number.startswith("37") and "370" in i.get_attribute("innerText"):
                i.click()
                break
            elif ci_number.startswith("34") and "340" in i.get_attribute("innerText"):
                i.click()
                break
        ul = wait.until(ec.presence_of_element_located((By.CSS_SELECTOR, "#tabs > ul")))
        a_list = ul.find_elements(By.TAG_NAME, "a")
        for i in a_list:
            if "Invoice Pre Shipment" in i.get_attribute("innerText"):
                driver.execute_script("arguments[0].click();", i)
                break

        frame = wait.until(ec.presence_of_element_located((By.CSS_SELECTOR, 'iframe[src *= "PREINVMVX.action"]')))
        driver.switch_to.default_content()
        driver.switch_to.frame(frame)
        # Ci number
        ci_no = driver.find_element(By.XPATH, '//*[@id="searchcino"]')
        ci_no.clear()
        ci_no.send_keys(ci_number)
        print(f"{ci_number} passed ✅")
        time.sleep(2)

        # Go
        go_button = driver.find_element(By.ID, 'searchId')
        go_button.click()
        time.sleep(2)
        invoice_number = driver.find_element(By.ID, 'excs_inv_no').get_attribute("value")
        print(invoice_number)
        invoice_date = driver.find_element(By.CSS_SELECTOR, "#inv_date").get_attribute("value")
        print(invoice_date)
        time.sleep(2)
        # FOB value
        fob_price = driver.find_element(By.ID, 'TOT_FOB').get_attribute("value")
        print("Fob Price:", fob_price)
        time.sleep(2)
        inv_desc_set = set()  # for unique Inv Desc
        hsn_code_set = set()  # for unique HSN Code
        # try:
        #     # COLINE/GST
        #     co_line = driver.find_element(By.XPATH, '//*[@id="ui-id-5"]/span')
        #     co_line.click()
        #     time.sleep(10)
        #     # Find all tables with id="tablea"
        #     tables = driver.find_elements("id", "tablea")  # find_elements returns a list
        #     for idx, table in enumerate(tables, start=1):
        #         # Find header row
        #         headers = table.find_elements("tag name", "th")
        #         header_texts = [h.text.strip() for h in headers]
        #
        #         if "Inv Desc" in header_texts and "HSN Code" in header_texts:
        #             # Find all data rows (skip header)
        #             rows = table.find_elements("tag name", "tr")[1:]  # skip header row
        #             if rows:
        #                 first_row = rows[0]
        #                 cells = first_row.find_elements("tag name", "td")
        #
        #                 # Get indices dynamically
        #                 inv_desc_idx = header_texts.index("Inv Desc")
        #                 hsn_code_idx = header_texts.index("HSN Code")
        #
        #                 inv_desc = cells[inv_desc_idx].text.strip()
        #                 hsn_code = cells[hsn_code_idx].text.strip()
        #
        #                 print(f"Table {idx}: Inv Desc = {inv_desc}, HSN Code = {hsn_code}")
        # except Exception as e:
        #     print(e)
        # return invoice_date, invoice_number, inv_desc, hsn_code
        try:
            # COLINE/GST
            co_line = driver.find_element(By.XPATH, '//*[@id="ui-id-5"]/span')
            co_line.click()
            time.sleep(10)

            tables = driver.find_elements(By.ID, "tablea")

            for idx, table in enumerate(tables, start=1):
                headers = table.find_elements(By.TAG_NAME, "th")
                header_texts = [h.text.strip() for h in headers]

                if "Inv Desc" in header_texts and "HSN Code" in header_texts:
                    inv_desc_idx = header_texts.index("Inv Desc")
                    hsn_code_idx = header_texts.index("HSN Code")
                    rows = table.find_elements(By.TAG_NAME, "tr")[1:]  # skip header
                    for row in rows:
                        cells = row.find_elements(By.TAG_NAME, "td")
                        if len(cells) > max(inv_desc_idx, hsn_code_idx):
                            inv_desc = cells[inv_desc_idx].text.strip()
                            hsn_code = cells[hsn_code_idx].text.strip()
                            if inv_desc:
                                inv_desc_set.add(inv_desc)
                            if hsn_code:
                                clean_hsn = hsn_code.split("-")[0].strip()
                                hsn_code_set.add(clean_hsn)
        except Exception as e:
            print(e)
        # 🔹 Print UNIQUE values
        # print("Unique Invoice Descriptions:")
        # for desc in inv_desc_set:
        #     print(desc)
        # print("\nUnique HSN Codes:")
        # for hsn in hsn_code_set:
        #     print(hsn)
        # ✅ Convert UNIQUE values to readable strings
        inv_desc_final = "\n".join(sorted(inv_desc_set))
        hsn_code_final = "\n".join(sorted(hsn_code_set))

        print(f"Final Inv Desc for GTN:\n{inv_desc_final}")
        print(f"Final HSN Code for GTN:\n{hsn_code_final}")

        return invoice_date, invoice_number, inv_desc_final, hsn_code_final, fob_price
        # return invoice_date, invoice_number, list(inv_desc_set), list(hsn_code_set)
    except Exception as e:
        print(e)


# scrape_invoice_number("3725025781", "99901207", "99901207")
# scrape_invoice_number("3725023499", "99901207", "99901207")

def normalize_exact(val):
    return Decimal(str(val)).quantize(Decimal("0.00"), rounding=ROUND_DOWN)


def gtn(booking_number, country_value, ci_number, invoice_date, invoice_number, inv_desc_final, hsn_code_final, fob_price, category_value):
    service = Service()
    options = Options()
    # options.add_argument("--headless")
    # options.add_argument("--no-sandbox")
    # options.add_argument("--window-size=1280,720")
    # options.add_argument("--disable-gpu")
    # options.add_argument("--remote-debugging-port=9222")
    # seleniumwire_options = {
    #     'disable_capture': False,  # ⬅ CRITICAL
    #     'verify_ssl': False
    # }
    options.add_experimental_option('detach', True)
    # Use webdriver_manager to automatically download the correct version of ChromeDriver
    # service = Service(ChromeDriverManager().install())
    driver = wire_webdriver.Chrome(service=service, options=options)
    # driver = selenium_webdriver.Chrome(service=service, options=options)
    wait = WebDriverWait(driver, 30)
    try:
        driver.get("https://network.infornexus.com/login")
        username = driver.find_element(By.CSS_SELECTOR, 'input[name="userid"]')
        username.send_keys("balaji.pandu@shahi")
        password = driver.find_element(By.CSS_SELECTOR, 'input[name="uPassword"]')
        password.send_keys("SEPL@1234")
        login_button = driver.find_element(By.CSS_SELECTOR, 'input#loginButton')
        login_button.click()

        continue_button = wait.until(ec.presence_of_element_located((By.ID, 'submitbutton')))
        continue_button.click()
        time.sleep(5)

        applications_link = wait.until(ec.element_to_be_clickable((By.ID, 'navmenu__applications')))
        applications_link.click()

        invoice_optn = driver.find_element(By.XPATH, '//*[@id="navmenu__inprogressinvoices"]')
        invoice_optn.click()

        invoice_input_label = wait.until(ec.presence_of_element_located((By.XPATH, '//span[contains(text(), "Invoice Number")]/ancestor::label')))
        input_field = invoice_input_label.find_element(By.XPATH, '//*[@id="fixed-outer-filter-content"]/div/div/div[2]/div/div[2]/span/span[2]/span/input')

        booking_number_str = str(int(booking_number))
        if len(booking_number_str) == 11:
            booking_number_str += '0'
        input_field.send_keys(booking_number_str)
        print(booking_number_str)

        apply = driver.find_element(By.XPATH, '//*[@id="fixed-outer-filter-content"]/div/div/div[2]/span/button[2]')
        apply.click()
        time.sleep(3)

        table = driver.find_element(By.CSS_SELECTOR, '#active > div > span > div > div > div.flexresults.hoverFocuses.singleFocus > table')
        tbody = table.find_element(By.TAG_NAME, 'tbody')
        rows = tbody.find_elements(By.TAG_NAME, 'tr')

        # invoice_found = False
        for row in rows:
            cells = row.find_elements(By.TAG_NAME, 'td')
            if len(cells) >= 4:
                invoice_issue_date = cells[1].text
                total_amount = float(cells[3].text.strip().replace(",", ""))
                name = cells[7].text
                print("Invoice Issue Date:", invoice_issue_date)
                print("Total Amount:", total_amount)
                print("Name:", name)
                print("--------------------")

                if invoice_issue_date:
                    try:
                        inv_number = wait.until(ec.element_to_be_clickable((By.XPATH, "//a[contains(@href, 'PageResolver.jsp?pageResolverType=OrdersViewDocumentResolver')]")))
                        action_chains = ActionChains(driver)
                        action_chains.double_click(inv_number).perform()
                    except NoSuchElementException:
                        print("Element not found")
                    time.sleep(5)
                    try:
                        try:
                            # inv_date
                            inv_date_text = driver.find_element(By.XPATH,
                                                                '//*[@id="sqeIdDivContent"]/form/table[7]/tbody/tr/td[2]/table/tbody/tr[2]/td[2]')
                            inv_date = inv_date_text.text
                            parsed_date = datetime.strptime(inv_date, "%Y-%m-%d")
                            formatted_issue_date = parsed_date.strftime("%d-%b-%y")
                            print("Inv value:", formatted_issue_date)
                        except:
                            try:
                                # 1. Parse format: 04-Dec-2025
                                date_obj = datetime.strptime(invoice_date, "%d-%b-%Y")

                                # 2. Convert to: Dec 04 2025   (portal format)
                                portal_date = date_obj.strftime("%b %d %Y")

                                # Extract day/month/year for dropdown selection
                                month = date_obj.month
                                day = date_obj.day
                                year = date_obj.year

                                # Select in dropdowns
                                month_select = Select(driver.find_element(By.ID, "CommercialInvoice_issueDate_month"))
                                month_select.select_by_value(str(month))

                                day_select = Select(driver.find_element(By.ID, "CommercialInvoice_issueDate_day"))
                                day_select.select_by_value(str(day))

                                year_select = Select(driver.find_element(By.ID, "CommercialInvoice_issueDate_year"))
                                year_select.select_by_visible_text(str(year))

                                print("✔ Invoice date filled:", portal_date)
                                time.sleep(5)
                                # filling identification page
                                country_s = country_value.strip().upper()
                                category_s = category_value.strip().upper()

                                print("finding table")
                                # ----------------------- REQUIRED FIELDS -----------------------
                                pending_fields = {
                                    "bank name",
                                    "vendor invoice number",
                                    "swift number",
                                    "bank city"
                                }
                                tables = wait.until(
                                    ec.presence_of_all_elements_located((By.CLASS_NAME, "offset-form-margin"))
                                )
                                for table in tables:
                                    rows = table.find_elements(By.TAG_NAME, "tr")

                                    for r in range(len(rows) - 1):

                                        label_tr = rows[r]
                                        input_tr = rows[r + 1]

                                        label_tds = label_tr.find_elements(By.TAG_NAME, "td")
                                        input_tds = input_tr.find_elements(By.TAG_NAME, "td")

                                        for col_index, label_td in enumerate(label_tds):

                                            label_text = label_td.text.strip().lower().replace("\xa0", " ")

                                            if col_index >= len(input_tds):
                                                continue

                                            inputs = input_tds[col_index].find_elements(By.TAG_NAME, "input")
                                            if not inputs:
                                                continue

                                            input_el = inputs[0]

                                            if not input_el.is_displayed() or not input_el.is_enabled():
                                                continue

                                            driver.execute_script(
                                                "arguments[0].scrollIntoView({block:'center'});", input_el
                                            )
                                            time.sleep(0.1)

                                            # ---------- BANK NAME ----------
                                            if "bank name" in label_text:
                                                input_el.clear()
                                                input_el.send_keys(
                                                    "HDFC BANK LTD.,"
                                                    if category_s in ("TOMMY", "TOM") and country_s in ( "PANAMA", "PAN", "PTY")
                                                    else "ICICI BANK LTD.,")
                                                pending_fields.remove("bank name")

                                            # ---------- VENDOR INVOICE ----------
                                            elif "vendor invoice number" in label_text:
                                                input_el.clear()
                                                input_el.send_keys(ci_number)
                                                pending_fields.remove("vendor invoice number")

                                            # ---------- SWIFT NUMBER ----------
                                            elif "swift number" in label_text:
                                                input_el.clear()
                                                input_el.send_keys(
                                                    "HDFCINBB"
                                                    if category_s in ("TOMMY", "TOM") and country_s in ("PANAMA", "PAN", "PTY")
                                                    else "ICICINBBCTS")
                                                pending_fields.remove("swift number")

                                            # ---------- BANK CITY / STATE ----------
                                            elif "bank city" in label_text:
                                                input_el.clear()
                                                input_el.send_keys(
                                                    """VATIKA ATRIUM, A-BLOCK, GOLF COURSE ROAD, SECTOR-53, GURGAON, HR-122002
                                                        IFSC CODE : HDFC0000572
                                                        ACCOUNT NUMBER: 05720310003348
                                                        CUSTOMER ID 11428803"""
                                                    if category_s in ("TOMMY", "TOM") and country_s in ("PANAMA", "PAN", "PTY")
                                                    else
                                                    """SCO 104-105, SECTOR 16,
                                                        FARIDABAD-121002
                                                        IFSC CODE : ICIC0000083
                                                        ACCOUNT NUMBER : 000706001289""")
                                                pending_fields.remove("bank city")
                                        # 🚨 Exit ROW loop if all fields done
                                        if not pending_fields:
                                            break
                                    # 🚨 Exit TABLE loop if all fields done
                                    if not pending_fields:
                                        break
                                time.sleep(1)
                                statement_text = (
                                    f"Description: {inv_desc_final}\n"
                                    f"HS code is : {hsn_code_final}\n"
                                    f"GST INV#: {invoice_number}\n"
                                    f"DT: {invoice_date}")

                                statement_text_europe = (
                                    "Statement on Origin:\n"
                                    "The exporter SHAHI EXPORTS PVT. LTD. "
                                    "(REX# INREX0588085481TC019) of the products covered by this document\n"
                                    "declares that, except where otherwise clearly indicated, these products are of "
                                    "Indian preferential origin according to rules of origin of the Generalised System "
                                    "of Preferences of the European Union and that the\n"
                                    "origin criterion met is \"W\" and HS code is : "
                                    f"{hsn_code_final}.\n"
                                    "EORI: (NL805768713)\n"
                                    f"Description: {inv_desc_final}\n"
                                    f"GST INV#: {invoice_number}\n"
                                    f"DT: {invoice_date}"
                                )
                                textarea = driver.find_element(
                                    By.XPATH,
                                    "//textarea[contains(@name,'propertyValue')]"
                                )

                                textarea.clear()
                                if country_value.lower() in ["europe", "eur"]:
                                    textarea.send_keys(statement_text_europe)
                                else:
                                    textarea.send_keys(statement_text)
                                time.sleep(8)
                                additional_terms_link = wait.until(ec.presence_of_element_located(
                                    (By.CSS_SELECTOR,
                                     'a.nounderline[href^="javascript:jumpToStep(\'AdditionalTerms\')"]')
                                ))

                                driver.execute_script("arguments[0].scrollIntoView({block:'center'});",
                                                      additional_terms_link)
                                time.sleep(1)
                                driver.execute_script("arguments[0].click();", additional_terms_link)
                                time.sleep(5)
                                # Pick the 3rd CommercialInvoice table
                                table = wait.until(
                                    ec.presence_of_element_located(
                                        (By.XPATH, "(//table[.//input[contains(@name,'CommercialInvoice_phrase')]])[3]")))

                                # Find all checkboxes inside that table
                                checkboxes = table.find_elements(By.XPATH, ".//input[@type='checkbox']")
                                for checkbox in checkboxes:
                                    if not checkbox.is_selected():
                                        driver.execute_script("arguments[0].click();", checkbox)
                                time.sleep(2)
                                # if there click else no
                                tables = driver.find_elements(By.XPATH, "//table[contains(@class,'pagecolor')]")

                                target_table = None
                                for table in tables:
                                    if "SPECIFY DOCUMENTS THAT YOU WILL PROVIDE OUTSIDE OF THE SYSTEM" in table.text.upper():
                                        target_table = table
                                        break
                                if not target_table:
                                    print("ℹ Required document table not found — skipping")
                                else:
                                    rows = target_table.find_elements(By.XPATH, ".//tr")

                                    for row in rows:
                                        try:
                                            row_text = row.text.upper()

                                            if "PACKING LIST COPY." in row_text or "PACKING SUMMARY COPY." in row_text:
                                                checkbox = row.find_element(By.XPATH, ".//input[@type='checkbox']")

                                                if not checkbox.is_selected():
                                                    driver.execute_script("arguments[0].click();", checkbox)
                                                    print(f"✔ Clicked checkbox for: {row_text.strip()}")

                                        except NoSuchElementException:
                                            continue
                                packing_method = wait.until(
                                    ec.element_to_be_clickable((By.ID, "CommercialInvoice_packingMethod")))
                                Select(packing_method).select_by_value("CT")
                                time.sleep(5)
                                if country_value and country_value.strip().lower() in ["europe", "eur"]:
                                    # 🔹 Click LOOK UP link (not input)
                                    lookup_link = wait.until(
                                        ec.element_to_be_clickable(
                                            (By.XPATH,
                                             "//input[@name='CommercialInvoice_seller_partyReference__2_refNumber']/ancestor::td/following-sibling::td//a[contains(text(),'Look')]")
                                        )
                                    )
                                    driver.execute_script(
                                        "arguments[0].scrollIntoView({block:'center'});",
                                        lookup_link
                                    )
                                    time.sleep(3)
                                    driver.execute_script("arguments[0].click();", lookup_link)

                                    time.sleep(3)
                                    # 2️⃣ Switch to Country popup iframe
                                    wait.until(ec.frame_to_be_available_and_switch_to_it(
                                            (By.XPATH, "//iframe[contains(@src,'CountryPopUp.jsp')]")))
                                    # 3️⃣ Click IN (INDIA)
                                    india_link = wait.until(ec.element_to_be_clickable((By.XPATH, "//td[@class='popuptablecell']/a[normalize-space()='IN']")))
                                    india_link.click()
                                    # Switch back to main page
                                    driver.switch_to.default_content()
                                    print("✅ Country set to INDIA successfully with events triggered.")
                                else:
                                    print("Country is not europe so skipping....")
                                try:
                                    preview_terms_link = wait.until(ec.presence_of_element_located((By.CSS_SELECTOR,
                                                                                     'a.nounderline[href^="javascript:jumpToStep(\'Review\')"]')))
                                    driver.execute_script("arguments[0].scrollIntoView({block:'center'});",
                                                          preview_terms_link)
                                    time.sleep(1)
                                    driver.execute_script("arguments[0].click();", preview_terms_link)
                                    print("Clicked on 'Preview'.")
                                except NoSuchElementException:
                                    print("Could not find 'Preview' link.")
                                    return False
                                time.sleep(5)
                                print("Clicked preview")
                                total_amount_dec = normalize_exact(total_amount)
                                fob_price_dec = normalize_exact(fob_price)
                                if total_amount_dec == fob_price_dec:
                                    print("Exact match – proceed")
                                    validate_button = driver.find_element(By.XPATH, "(//input[@value='Validate'])[1]")
                                    driver.execute_script("arguments[0].click();", validate_button)
                                    time.sleep(10)
                                    approve_button = driver.find_element(By.XPATH,
                                                                         '//*[@id="sqeIdDivContent"]/form/table[2]/tbody/tr/td[2]/table/tbody/tr/td[2]/table/tbody/tr/td[1]/input')
                                    driver.execute_script("arguments[0].click();", approve_button)
                                    time.sleep(10)
                                    ok_button = driver.find_element(By.XPATH,
                                                                    '//*[@id="PasswordSignDoc"]/table/tbody/tr[3]/td/table/tbody/tr/td[3]/table/tbody/tr/td[1]/input')
                                    driver.execute_script("arguments[0].click();", ok_button)
                                    time.sleep(10)
                                    driver.switch_to.alert.accept()
                                    time.sleep(5)
                                else:
                                    data = {
                                        "Booking Number": booking_number,
                                        "Error": f"Price Mismatch",
                                        "Date/Time": datetime.now(),
                                    }
                                    add_data(data)
                                    return False
                                # again go to invoice number search
                                applications_link = wait.until(
                                    ec.element_to_be_clickable((By.ID, 'navmenu__applications')))
                                applications_link.click()

                                invoice_optn = driver.find_element(By.XPATH, '//*[@id="navmenu__inprogressinvoices"]')
                                invoice_optn.click()

                                invoice_input_label = wait.until(ec.presence_of_element_located(
                                    (By.XPATH, '//span[contains(text(), "Invoice Number")]/ancestor::label')))
                                input_field = invoice_input_label.find_element(By.XPATH,
                                                                               '//*[@id="fixed-outer-filter-content"]/div/div/div[2]/div/div[2]/span/span[2]/span/input')

                                booking_number_str = str(int(booking_number))
                                if len(booking_number_str) == 11:
                                    booking_number_str += '0'
                                input_field.send_keys(booking_number_str)
                                print(booking_number_str)

                                apply = driver.find_element(By.XPATH,
                                                            '//*[@id="fixed-outer-filter-content"]/div/div/div[2]/span/button[2]')
                                apply.click()
                                time.sleep(3)
                                try:
                                    inv_number = wait.until(ec.element_to_be_clickable((By.XPATH,
                                                                                        "//a[contains(@href, 'PageResolver.jsp?pageResolverType=OrdersViewDocumentResolver')]")))
                                    action_chains = ActionChains(driver)
                                    action_chains.double_click(inv_number).perform()
                                except NoSuchElementException:
                                    print("Element not found")
                                time.sleep(3)
                                # to download the Commercial Invoice
                                # hover_elements = wait.until(
                                #     ec.presence_of_all_elements_located((By.CSS_SELECTOR, 'div[style*="cursor: pointer"]')))
                                hover_elements = wait.until(ec.presence_of_all_elements_located(
                                    (By.CSS_SELECTOR, 'button.btn-menu.popupmenu-trigger[title="Print / PDF"]')))
                                driver.execute_script("arguments[0].click();", hover_elements[0])
                                print("clickinggggggggggggggggggg")
                                time.sleep(3)
                                view_pdf_options = wait.until(ec.presence_of_all_elements_located(
                                    (By.CSS_SELECTOR, 'a[href^="javascript:loadDocumentPDF"][role="menuitem"]')))
                                view_pdf_options[0].click()
                                time.sleep(5)

                                pdf_url = None
                                cookies = None
                                for request in driver.requests:
                                    if 'CommercialInvoicePDF.jsp' in request.url and request.response:
                                        pdf_url = request.url
                                        print(f"URL: {request.url}")
                                        print(f"Method: {request.method}")
                                        print(f"Status Code: {request.response.status_code}")

                                        cookies = {cookie['name']: cookie['value'] for cookie in driver.get_cookies()}
                                        print("Captured Cookies:", cookies)
                                        break

                                if pdf_url and cookies:
                                    try:
                                        headers = {
                                            'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/127.0.0.0 Safari/537.36',
                                            'Accept': 'application/pdf',
                                            'Referer': 'https://network.infornexus.com/',
                                        }

                                        response = requests.get(pdf_url, headers=headers, cookies=cookies, stream=True)
                                        response.raise_for_status()

                                        final_output_path = f'D:/Renamed-PDF/{booking_number_str}-{ci_number}-INV.pdf'
                                        with open(final_output_path, 'wb') as f:
                                            f.write(response.content)

                                        print('PDF downloaded and saved as:', final_output_path)
                                        close_button = driver.find_element(By.CSS_SELECTOR, '#rsModalCloseButton0')
                                        driver.execute_script("arguments[0].click();", close_button)
                                    except requests.RequestException as e:
                                        print('Error while downloading PDF:', e)
                                        data = {
                                            "Booking Number": booking_number,
                                            "Error": f"Error while downloading PDF: INV",
                                            "Date/Time": datetime.now(),
                                        }
                                        add_data(data)
                                        return False
                                else:
                                    print("PDF URL or cookies not captured.")
                                    data = {
                                        "Booking Number": booking_number,
                                        "Error": f"Error while downloading PDF: INV",
                                        "Date/Time": datetime.now(),
                                    }
                                    add_data(data)
                                    return False
                                time.sleep(5)
                                # to download the PL Invoice
                                applications_link = wait.until(
                                    ec.element_to_be_clickable((By.ID, 'navmenu__applications')))
                                applications_link.click()
                                pl_option = driver.find_element(By.XPATH, '//*[@id="navmenu__inprogresspackinglists"]')
                                pl_option.click()
                                invoice_input_label = wait.until(ec.presence_of_element_located(
                                    (By.XPATH, '//span[contains(text(), "Packing List Ref Number")]/ancestor::label')))
                                input_field = invoice_input_label.find_element(By.XPATH,
                                                                               '//*[@id="fixed-outer-filter-content"]/div/div/div[2]/div/div[2]/span/span[2]/span/input')
                                input_field.send_keys(str(int(booking_number)))
                                apply = driver.find_element(By.XPATH,
                                                            '//*[@id="fixed-outer-filter-content"]/div/div/div[2]/span/button[2]')
                                apply.click()

                                try:
                                    inv_number = wait.until(ec.element_to_be_clickable((By.XPATH,
                                                                                        "//a[contains(@href, 'PageResolver.jsp?pageResolverType=OrdersViewDocumentResolver')]")))
                                    action_chains = ActionChains(driver)
                                    action_chains.double_click(inv_number).perform()
                                except NoSuchElementException:
                                    print("Element not found")
                                time.sleep(8)
                                # hover_elements = wait.until(
                                #     ec.presence_of_all_elements_located((By.CSS_SELECTOR, 'div[style*="cursor: pointer"]')))
                                hover_elements = wait.until(ec.presence_of_all_elements_located(
                                    (By.CSS_SELECTOR, 'button.btn-menu.popupmenu-trigger[title="Print / PDF"]')
                                ))
                                driver.execute_script("arguments[0].click();", hover_elements[0])
                                print("clickinggggggggggggggggggg packing")
                                time.sleep(3)
                                view_pdf_options = wait.until(ec.presence_of_all_elements_located(
                                    (By.CSS_SELECTOR, 'a[href="javascript:loadPDF();"][role="menuitem"]')
                                ))
                                view_pdf_options[0].click()

                                time.sleep(10)
                                # Capture the network traffic after clicking "View PDF"
                                pdf_url = None
                                cookies = None
                                for request in driver.requests:
                                    if 'PackingManifestPDF.jsp' in request.url:
                                        # Capture the URL
                                        pdf_url = request.url

                                        # Capture the response details
                                        print(f"URL: {request.url}")
                                        print(f"Method: {request.method}")
                                        print(f"Status Code: {request.response.status_code}")
                                        # Capture cookies
                                        cookies = {cookie['name']: cookie['value'] for cookie in driver.get_cookies()}
                                        print("Captured Cookies:", cookies)
                                        break
                                # Optional: Re-download the PDF using the captured URL and cookies
                                if pdf_url and cookies:
                                    try:
                                        headers = {
                                            'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/127.0.0.0 Safari/537.36',
                                            'Accept': 'application/pdf',
                                            'Referer': 'https://network.infornexus.com/',
                                        }

                                        # Perform the actual request to download the PDF
                                        response = requests.get(pdf_url, headers=headers, cookies=cookies, stream=True)
                                        response.raise_for_status()  # Check if the request was successful

                                        # Save the PDF data to a new file in D:/
                                        final_output_path = Path(
                                            f'D:/Renamed-PDF/{booking_number_str}-{ci_number}-PL.pdf')
                                        with open(final_output_path, 'wb') as f:
                                            f.write(response.content)
                                        print('PDF downloaded and saved as:', final_output_path)
                                    except requests.RequestException as e:
                                        print('Error while downloading PDF:', e)
                                        data = {
                                            "Booking Number": booking_number,
                                            "Error": f"Error while downloading PDF: PL",
                                            "Date/Time": datetime.now(),
                                        }
                                        add_data(data)
                                        return False
                                else:
                                    print("PDF URL or cookies not captured.")
                                    data = {
                                        "Booking Number": booking_number,
                                        "Error": f"Error while downloading PDF: PL",
                                        "Date/Time": datetime.now(),
                                    }
                                    add_data(data)
                                    return False
                            except Exception as e:
                                print("Error during invoice creation:", e)
                                return False
                        # to download the Commercial Invoice directly
                        # hover_elements = wait.until(
                        #     ec.presence_of_all_elements_located((By.CSS_SELECTOR, 'div[style*="cursor: pointer"]')))
                        hover_elements = wait.until(ec.presence_of_all_elements_located((By.CSS_SELECTOR, 'button.btn-menu.popupmenu-trigger[title="Print / PDF"]')))
                        driver.execute_script("arguments[0].click();", hover_elements[0])
                        print("clickinggggggggggggggggggg")
                        # Check if there are at least 2 matching elements
                        # if len(hover_elements) >= 2:
                        #     # Hover over the second element (index 1)
                        #     actions = ActionChains(driver)
                        #     actions.move_to_element(hover_elements[1]).perform()
                        # else:
                        #     print("Less than two hover elements found.")
                        time.sleep(3)
                        view_pdf_options = wait.until(ec.presence_of_all_elements_located(
                            (By.CSS_SELECTOR, 'a[href^="javascript:loadDocumentPDF"][role="menuitem"]')
                        ))
                        view_pdf_options[0].click()
                        # view_pdf_option = wait.until(ec.element_to_be_clickable(
                        #     (By.CSS_SELECTOR, "a[id*='_adjustHtmlDropDown'][href*='CommercialInvoice']")))
                        # view_pdf_option.click()
                        time.sleep(5)
                        pdf_url = None
                        cookies = None
                        for request in driver.requests:
                            if 'CommercialInvoicePDF.jsp' in request.url and request.response:
                                pdf_url = request.url
                                print(f"URL: {request.url}")
                                print(f"Method: {request.method}")
                                print(f"Status Code: {request.response.status_code}")

                                cookies = {cookie['name']: cookie['value'] for cookie in driver.get_cookies()}
                                print("Captured Cookies:", cookies)
                                break
                        if pdf_url and cookies:
                            try:
                                headers = {
                                    'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/127.0.0.0 Safari/537.36',
                                    'Accept': 'application/pdf',
                                    'Referer': 'https://network.infornexus.com/',
                                }

                                response = requests.get(pdf_url, headers=headers, cookies=cookies, stream=True)
                                response.raise_for_status()

                                final_output_path = f'D:/Renamed-PDF/{booking_number_str}-{ci_number}-INV.pdf'
                                with open(final_output_path, 'wb') as f:
                                    f.write(response.content)

                                print('PDF downloaded and saved as:', final_output_path)
                                close_button = driver.find_element(By.CSS_SELECTOR, '#rsModalCloseButton0')
                                driver.execute_script("arguments[0].click();", close_button)
                            except requests.RequestException as e:
                                print('Error while downloading PDF:', e)
                                data = {
                                    "Booking Number": booking_number,
                                    "Error": f"Error while downloading PDF: INV",
                                    "Date/Time": datetime.now(),
                                }
                                add_data(data)
                                return False
                        else:
                            print("PDF URL or cookies not captured.")
                            data = {
                                "Booking Number": booking_number,
                                "Error": f"Error while downloading PDF: INV",
                                "Date/Time": datetime.now(),
                            }
                            add_data(data)
                            return False
                        time.sleep(5)
                        # to download the PL Invoice
                        applications_link = wait.until(ec.element_to_be_clickable((By.ID, 'navmenu__applications')))
                        applications_link.click()
                        pl_option = driver.find_element(By.XPATH, '//*[@id="navmenu__inprogresspackinglists"]')
                        pl_option.click()
                        invoice_input_label = wait.until(ec.presence_of_element_located(
                            (By.XPATH, '//span[contains(text(), "Packing List Ref Number")]/ancestor::label')))
                        input_field = invoice_input_label.find_element(By.XPATH,
                                                                       '//*[@id="fixed-outer-filter-content"]/div/div/div[2]/div/div[2]/span/span[2]/span/input')
                        input_field.send_keys(str(int(booking_number)))
                        apply = driver.find_element(By.XPATH,
                                                    '//*[@id="fixed-outer-filter-content"]/div/div/div[2]/span/button[2]')
                        apply.click()

                        try:
                            inv_number = wait.until(ec.element_to_be_clickable((By.XPATH, "//a[contains(@href, 'PageResolver.jsp?pageResolverType=OrdersViewDocumentResolver')]")))
                            action_chains = ActionChains(driver)
                            action_chains.double_click(inv_number).perform()
                        except NoSuchElementException:
                            print("Element not found")
                        time.sleep(8)
                        # Wait until the elements are present
                        # hover_elements = wait.until(ec.presence_of_all_elements_located((By.CSS_SELECTOR, 'div[style*="cursor: pointer"]')))
                        hover_elements = wait.until(ec.presence_of_all_elements_located(
                            (By.CSS_SELECTOR, 'button.btn-menu.popupmenu-trigger[title="Print / PDF"]')
                        ))
                        driver.execute_script("arguments[0].click();", hover_elements[0])
                        print("clickinggggggggggggggggggg packing")
                        time.sleep(3)
                        # # Check if there are at least 2 matching elements
                        # if len(hover_elements) >= 2:
                        #     # Hover over the second element (index 1)
                        #     actions = ActionChains(driver)
                        #     actions.move_to_element(hover_elements[1]).perform()
                        # else:
                        #     print("Less than two hover elements found.")
                        view_pdf_options = wait.until(ec.presence_of_all_elements_located(
                            (By.CSS_SELECTOR, 'a[href="javascript:loadPDF();"][role="menuitem"]')
                        ))
                        view_pdf_options[0].click()

                        time.sleep(10)
                        # Capture the network traffic after clicking "View PDF"
                        pdf_url = None
                        cookies = None

                        for request in driver.requests:
                            if 'PackingManifestPDF.jsp' in request.url:
                                # Capture the URL
                                pdf_url = request.url

                                # Capture the response details
                                print(f"URL: {request.url}")
                                print(f"Method: {request.method}")
                                print(f"Status Code: {request.response.status_code}")
                                # Capture cookies
                                cookies = {cookie['name']: cookie['value'] for cookie in driver.get_cookies()}
                                print("Captured Cookies:", cookies)
                                break

                        # Optional: Re-download the PDF using the captured URL and cookies
                        if pdf_url and cookies:
                            try:
                                headers = {
                                    'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/127.0.0.0 Safari/537.36',
                                    'Accept': 'application/pdf',
                                    'Referer': 'https://network.infornexus.com/',
                                }

                                # Perform the actual request to download the PDF
                                response = requests.get(pdf_url, headers=headers, cookies=cookies, stream=True)
                                response.raise_for_status()  # Check if the request was successful
                                # Save the PDF data to a new file in D:/
                                final_output_path = Path(f'D:/Renamed-PDF/{booking_number_str}-{ci_number}-PL.pdf')
                                with open(final_output_path, 'wb') as f:
                                    f.write(response.content)
                                print('PDF downloaded and saved as:', final_output_path)
                                data = {
                                    "Booking Number": booking_number_str,
                                    "Status": "Completed",
                                    "Date/Time": datetime.now(),
                                }

                                add_data(data)
                            except requests.RequestException as e:
                                print('Error while re-downloading PDF:', e)
                                data = {
                                    "Booking Number": booking_number,
                                    "Error": f"Error while downloading PDF: PL",
                                    "Date/Time": datetime.now(),
                                }
                                add_data(data)
                                return False
                        else:
                            print("PDF URL or cookies not captured.")
                            data = {
                                "Booking Number": booking_number,
                                "Error": f"Error while downloading PDF: PL",
                                "Date/Time": datetime.now(),
                            }
                            add_data(data)
                            return False
                    except Exception as e:
                        print("Error:", {e})
                        return False
                else:
                    try:
                        inv_number = wait.until(ec.element_to_be_clickable((By.XPATH, "//a[contains(@href, 'PageResolver.jsp?pageResolverType=OrdersViewDocumentResolver')]")))
                        action_chains = ActionChains(driver)
                        action_chains.double_click(inv_number).perform()

                        time.sleep(3)
                        # 1. Parse format: 04-Dec-2025
                        date_obj = datetime.strptime(invoice_date, "%d-%b-%Y")
                        # 2. Convert to: Dec 04 2025   (portal format)
                        portal_date = date_obj.strftime("%b %d %Y")
                        # Extract day/month/year for dropdown selection
                        month = date_obj.month
                        day = date_obj.day
                        year = date_obj.year
                        # Select in dropdowns
                        month_select = Select(driver.find_element(By.ID, "CommercialInvoice_issueDate_month"))
                        month_select.select_by_value(str(month))

                        day_select = Select(driver.find_element(By.ID, "CommercialInvoice_issueDate_day"))
                        day_select.select_by_value(str(day))

                        year_select = Select(driver.find_element(By.ID, "CommercialInvoice_issueDate_year"))
                        year_select.select_by_visible_text(str(year))

                        print("✔ Invoice date filled:", portal_date)
                        time.sleep(5)
                        # filling identification page
                        country_s = country_value.strip().upper()
                        category_s = category_value.strip().upper()
                        print("finding table")
                        # ----------------------- REQUIRED FIELDS -----------------------
                        pending_fields = {
                            "bank name",
                            "vendor invoice number",
                            "swift number",
                            "bank city"
                        }
                        tables = wait.until(
                            ec.presence_of_all_elements_located((By.CLASS_NAME, "offset-form-margin"))
                        )
                        for table in tables:
                            rows = table.find_elements(By.TAG_NAME, "tr")
                            for r in range(len(rows) - 1):
                                label_tr = rows[r]
                                input_tr = rows[r + 1]

                                label_tds = label_tr.find_elements(By.TAG_NAME, "td")
                                input_tds = input_tr.find_elements(By.TAG_NAME, "td")
                                for col_index, label_td in enumerate(label_tds):

                                    label_text = label_td.text.strip().lower().replace("\xa0", " ")

                                    if col_index >= len(input_tds):
                                        continue

                                    inputs = input_tds[col_index].find_elements(By.TAG_NAME, "input")
                                    if not inputs:
                                        continue

                                    input_el = inputs[0]

                                    if not input_el.is_displayed() or not input_el.is_enabled():
                                        continue
                                    driver.execute_script("arguments[0].scrollIntoView({block:'center'});", input_el)
                                    time.sleep(0.1)

                                    # ---------- BANK NAME ----------
                                    if "bank name" in label_text:
                                        input_el.clear()
                                        input_el.send_keys(
                                            "HDFC BANK LTD.,"
                                            if category_s in ("TOMMY", "TOM") and country_s in ("PANAMA", "PAN", "PTY")
                                            else "ICICI BANK LTD.,")
                                        pending_fields.remove("bank name")

                                    # ---------- VENDOR INVOICE ----------
                                    elif "vendor invoice number" in label_text:
                                        input_el.clear()
                                        input_el.send_keys(ci_number)
                                        pending_fields.remove("vendor invoice number")

                                    # ---------- SWIFT NUMBER ----------
                                    elif "swift number" in label_text:
                                        input_el.clear()
                                        input_el.send_keys(
                                            "HDFCINBB"
                                            if category_s in ("TOMMY", "TOM") and country_s in ("PANAMA", "PAN", "PTY")
                                            else "ICICINBBCTS")
                                        pending_fields.remove("swift number")

                                    # ---------- BANK CITY / STATE ----------
                                    elif "bank city" in label_text:
                                        input_el.clear()
                                        input_el.send_keys(
                                            """VATIKA ATRIUM, A-BLOCK, GOLF COURSE ROAD, SECTOR-53, GURGAON, HR-122002
                                                IFSC CODE : HDFC0000572
                                                ACCOUNT NUMBER: 05720310003348
                                                CUSTOMER ID 11428803"""
                                            if category_s in ("TOMMY", "TOM") and country_s in ("PANAMA", "PAN", "PTY")
                                            else
                                            """SCO 104-105, SECTOR 16,
                                                FARIDABAD-121002
                                                IFSC CODE : ICIC0000083
                                                ACCOUNT NUMBER : 000706001289""")
                                        pending_fields.remove("bank city")
                                # 🚨 Exit ROW loop if all fields done
                                if not pending_fields:
                                    break
                            # 🚨 Exit TABLE loop if all fields done
                            if not pending_fields:
                                break
                        time.sleep(1)
                        # vendor comments
                        statement_text = (
                            f"Description: {inv_desc_final}\n"
                            f"HS code is : {hsn_code_final}\n"
                            f"GST INV#: {invoice_number}\n"
                            f"DT: {invoice_date}"
                        )

                        statement_text_europe = (
                            "Statement on Origin:\n"
                            "The exporter SHAHI EXPORTS PVT. LTD. "
                            "(REX# INREX0588085481TC019) of the products covered by this document\n"
                            "declares that, except where otherwise clearly indicated, these products are of "
                            "Indian preferential origin according to rules of origin of the Generalised System "
                            "of Preferences of the European Union and that the\n"
                            "origin criterion met is \"W\" and HS code is : "
                            f"{hsn_code_final}.\n"
                            "EORI: (NL805768713)\n"
                            f"Description: {inv_desc_final}\n"
                            f"GST INV#: {invoice_number}\n"
                            f"DT: {invoice_date}"
                        )

                        textarea = driver.find_element(
                            By.XPATH,
                            "//textarea[contains(@name,'propertyValue')]")
                        textarea.clear()
                        if country_value.lower() in ["europe", "eur"]:
                            textarea.send_keys(statement_text_europe)
                        else:
                            textarea.send_keys(statement_text)
                        time.sleep(8)
                        additional_terms_link = wait.until(ec.presence_of_element_located(
                            (By.CSS_SELECTOR,
                             'a.nounderline[href^="javascript:jumpToStep(\'AdditionalTerms\')"]')
                        ))

                        driver.execute_script("arguments[0].scrollIntoView({block:'center'});",
                                              additional_terms_link)
                        time.sleep(1)
                        driver.execute_script("arguments[0].click();", additional_terms_link)
                        time.sleep(5)
                        # Pick the 3rd CommercialInvoice table
                        table = wait.until(
                            ec.presence_of_element_located(
                                (By.XPATH, "(//table[.//input[contains(@name,'CommercialInvoice_phrase')]])[3]")
                            )
                        )

                        # Find all checkboxes inside that table
                        checkboxes = table.find_elements(By.XPATH, ".//input[@type='checkbox']")
                        for checkbox in checkboxes:
                            if not checkbox.is_selected():
                                driver.execute_script("arguments[0].click();", checkbox)
                        time.sleep(2)
                        # if there click else no
                        tables = driver.find_elements(By.XPATH, "//table[contains(@class,'pagecolor')]")

                        target_table = None
                        for table in tables:
                            if "SPECIFY DOCUMENTS THAT YOU WILL PROVIDE OUTSIDE OF THE SYSTEM" in table.text.upper():
                                target_table = table
                                break
                        if not target_table:
                            print("ℹ Required document table not found — skipping")
                        else:
                            rows = target_table.find_elements(By.XPATH, ".//tr")

                            for row in rows:
                                try:
                                    row_text = row.text.upper()

                                    if "PACKING LIST COPY." in row_text or "PACKING SUMMARY COPY." in row_text:
                                        checkbox = row.find_element(By.XPATH, ".//input[@type='checkbox']")

                                        if not checkbox.is_selected():
                                            driver.execute_script("arguments[0].click();", checkbox)
                                            print(f"✔ Clicked checkbox for: {row_text.strip()}")

                                except NoSuchElementException:
                                    continue

                        packing_method = wait.until(
                            ec.element_to_be_clickable((By.ID, "CommercialInvoice_packingMethod")))
                        Select(packing_method).select_by_value("CT")
                        time.sleep(5)
                        if country_value and country_value.strip().lower() in ["europe", "eur"]:
                            # 🔹 Click LOOK UP link (not input)
                            lookup_link = wait.until(
                                ec.element_to_be_clickable(
                                    (By.XPATH,
                                     "//input[@name='CommercialInvoice_seller_partyReference__2_refNumber']/ancestor::td/following-sibling::td//a[contains(text(),'Look')]")
                                )
                            )

                            driver.execute_script(
                                "arguments[0].scrollIntoView({block:'center'});",
                                lookup_link
                            )
                            time.sleep(3)
                            driver.execute_script("arguments[0].click();", lookup_link)
                            time.sleep(3)
                            # 2️⃣ Switch to Country popup iframe
                            wait.until(ec.frame_to_be_available_and_switch_to_it(
                                (By.XPATH, "//iframe[contains(@src,'CountryPopUp.jsp')]")))
                            # 3️⃣ Click IN (INDIA)
                            india_link = wait.until(ec.element_to_be_clickable(
                                (By.XPATH, "//td[@class='popuptablecell']/a[normalize-space()='IN']")))
                            india_link.click()
                            # Switch back to main page
                            driver.switch_to.default_content()
                            print("✅ Country set to INDIA successfully with events triggered.")
                        else:
                            print("Country is not europe so skipping....")
                        try:
                            preview_terms_link = wait.until(ec.presence_of_element_located(
                                (By.CSS_SELECTOR, 'a.nounderline[href^="javascript:jumpToStep(\'Review\')"]')))
                            driver.execute_script("arguments[0].scrollIntoView({block:'center'});",
                                                  preview_terms_link)
                            time.sleep(1)
                            driver.execute_script("arguments[0].click();", preview_terms_link)
                            print("Clicked on 'Preview'.")
                        except NoSuchElementException:
                            print("Could not find 'Preview' link.")
                            return False
                        time.sleep(5)
                        print("Clicked preview")
                        total_amount_dec = normalize_exact(total_amount)
                        fob_price_dec = normalize_exact(fob_price)
                        if total_amount_dec == fob_price_dec:
                            print("Exact match – proceed")
                            validate_button = driver.find_element(By.XPATH, "(//input[@value='Validate'])[1]")
                            driver.execute_script("arguments[0].click();", validate_button)
                            time.sleep(10)
                            approve_button = driver.find_element(By.XPATH,
                                                                 '//*[@id="sqeIdDivContent"]/form/table[2]/tbody/tr/td[2]/table/tbody/tr/td[2]/table/tbody/tr/td[1]/input')
                            driver.execute_script("arguments[0].click();", approve_button)
                            time.sleep(5)
                            ok_button = driver.find_element(By.XPATH,
                                                            '//*[@id="PasswordSignDoc"]/table/tbody/tr[3]/td/table/tbody/tr/td[3]/table/tbody/tr/td[1]/input')
                            driver.execute_script("arguments[0].click();", ok_button)
                            time.sleep(5)
                            driver.switch_to.alert.accept()
                            time.sleep(5)
                        else:
                            data = {
                                "Booking Number": booking_number,
                                "Error": f"Price Mismatch",
                                "Date/Time": datetime.now(),
                            }
                            add_data(data)
                            return False
                        # again go to invoice number search
                        applications_link = wait.until(
                            ec.element_to_be_clickable((By.ID, 'navmenu__applications')))
                        applications_link.click()

                        invoice_optn = driver.find_element(By.XPATH, '//*[@id="navmenu__inprogressinvoices"]')
                        invoice_optn.click()

                        invoice_input_label = wait.until(ec.presence_of_element_located(
                            (By.XPATH, '//span[contains(text(), "Invoice Number")]/ancestor::label')))
                        input_field = invoice_input_label.find_element(By.XPATH,
                                                                       '//*[@id="fixed-outer-filter-content"]/div/div/div[2]/div/div[2]/span/span[2]/span/input')

                        booking_number_str = str(int(booking_number))
                        if len(booking_number_str) == 11:
                            booking_number_str += '0'
                        input_field.send_keys(booking_number_str)
                        print(booking_number_str)

                        apply = driver.find_element(By.XPATH,
                                                    '//*[@id="fixed-outer-filter-content"]/div/div/div[2]/span/button[2]')
                        apply.click()
                        time.sleep(3)
                        try:
                            inv_number = wait.until(ec.element_to_be_clickable((By.XPATH,
                                                                                "//a[contains(@href, 'PageResolver.jsp?pageResolverType=OrdersViewDocumentResolver')]")))
                            action_chains = ActionChains(driver)
                            action_chains.double_click(inv_number).perform()
                        except NoSuchElementException:
                            print("Element not found")
                        time.sleep(3)
                        # to download the Commercial Invoice
                        # hover_elements = wait.until(
                        #     ec.presence_of_all_elements_located((By.CSS_SELECTOR, 'div[style*="cursor: pointer"]')))
                        hover_elements = wait.until(ec.presence_of_all_elements_located((By.CSS_SELECTOR, 'button.btn-menu.popupmenu-trigger[title="Print / PDF"]')))
                        driver.execute_script("arguments[0].click();", hover_elements[0])
                        print("clickinggggggggggggggggggg")
                        time.sleep(3)
                        view_pdf_options = wait.until(ec.presence_of_all_elements_located(
                            (By.CSS_SELECTOR, 'a[href^="javascript:loadDocumentPDF"][role="menuitem"]')))
                        view_pdf_options[0].click()
                        time.sleep(5)

                        pdf_url = None
                        cookies = None

                        for request in driver.requests:
                            if 'CommercialInvoicePDF.jsp' in request.url and request.response:
                                pdf_url = request.url
                                print(f"URL: {request.url}")
                                print(f"Method: {request.method}")
                                print(f"Status Code: {request.response.status_code}")

                                cookies = {cookie['name']: cookie['value'] for cookie in driver.get_cookies()}
                                print("Captured Cookies:", cookies)
                                break

                        if pdf_url and cookies:
                            try:
                                headers = {
                                    'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/127.0.0.0 Safari/537.36',
                                    'Accept': 'application/pdf',
                                    'Referer': 'https://network.infornexus.com/',
                                }

                                response = requests.get(pdf_url, headers=headers, cookies=cookies, stream=True)
                                response.raise_for_status()

                                final_output_path = f'D:/Renamed-PDF/{booking_number_str}-{ci_number}-INV.pdf'
                                with open(final_output_path, 'wb') as f:
                                    f.write(response.content)

                                print('PDF downloaded and saved as:', final_output_path)
                                close_button = driver.find_element(By.CSS_SELECTOR, '#rsModalCloseButton0')
                                driver.execute_script("arguments[0].click();", close_button)
                            except requests.RequestException as e:
                                print('Error while downloading PDF:', e)
                                data = {
                                    "Booking Number": booking_number,
                                    "Error": f"Error while downloading PDF: INV",
                                    "Date/Time": datetime.now(),
                                }
                                add_data(data)
                                return False
                        else:
                            print("PDF URL or cookies not captured.")
                            data = {
                                "Booking Number": booking_number,
                                "Error": f"Error while downloading PDF: INV",
                                "Date/Time": datetime.now(),
                            }
                            add_data(data)
                            return False
                        time.sleep(5)
                        # to download the PL Invoice
                        applications_link = wait.until(ec.element_to_be_clickable((By.ID, 'navmenu__applications')))
                        applications_link.click()
                        pl_option = driver.find_element(By.XPATH, '//*[@id="navmenu__inprogresspackinglists"]')
                        pl_option.click()
                        invoice_input_label = wait.until(ec.presence_of_element_located(
                            (By.XPATH, '//span[contains(text(), "Packing List Ref Number")]/ancestor::label')))
                        input_field = invoice_input_label.find_element(By.XPATH,
                                                                       '//*[@id="fixed-outer-filter-content"]/div/div/div[2]/div/div[2]/span/span[2]/span/input')
                        input_field.send_keys(str(int(booking_number)))
                        apply = driver.find_element(By.XPATH,
                                                    '//*[@id="fixed-outer-filter-content"]/div/div/div[2]/span/button[2]')
                        apply.click()

                        try:
                            inv_number = wait.until(ec.element_to_be_clickable((By.XPATH, "//a[contains(@href, 'PageResolver.jsp?pageResolverType=OrdersViewDocumentResolver')]")))
                            action_chains = ActionChains(driver)
                            action_chains.double_click(inv_number).perform()
                        except NoSuchElementException:
                            print("Element not found")
                        time.sleep(8)
                        # hover_elements = wait.until(
                        #     ec.presence_of_all_elements_located((By.CSS_SELECTOR, 'div[style*="cursor: pointer"]')))
                        hover_elements = wait.until(ec.presence_of_all_elements_located(
                            (By.CSS_SELECTOR, 'button.btn-menu.popupmenu-trigger[title="Print / PDF"]')
                        ))
                        driver.execute_script("arguments[0].click();", hover_elements[0])
                        print("clickinggggggggggggggggggg packing")
                        time.sleep(3)
                        view_pdf_options = wait.until(ec.presence_of_all_elements_located(
                            (By.CSS_SELECTOR, 'a[href="javascript:loadPDF();"][role="menuitem"]')
                        ))
                        view_pdf_options[0].click()

                        time.sleep(10)
                        # Capture the network traffic after clicking "View PDF"
                        pdf_url = None
                        cookies = None
                        for request in driver.requests:
                            if 'PackingManifestPDF.jsp' in request.url:
                                # Capture the URL
                                pdf_url = request.url

                                # Capture the response details
                                print(f"URL: {request.url}")
                                print(f"Method: {request.method}")
                                print(f"Status Code: {request.response.status_code}")
                                # Capture cookies
                                cookies = {cookie['name']: cookie['value'] for cookie in driver.get_cookies()}
                                print("Captured Cookies:", cookies)
                                break
                        # Optional: Re-download the PDF using the captured URL and cookies
                        if pdf_url and cookies:
                            try:
                                headers = {
                                    'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/127.0.0.0 Safari/537.36',
                                    'Accept': 'application/pdf',
                                    'Referer': 'https://network.infornexus.com/',
                                }

                                # Perform the actual request to download the PDF
                                response = requests.get(pdf_url, headers=headers, cookies=cookies, stream=True)
                                response.raise_for_status()  # Check if the request was successful

                                # Save the PDF data to a new file in D:/
                                final_output_path = Path(f'D:/Renamed-PDF/{booking_number_str}-{ci_number}-PL.pdf')
                                with open(final_output_path, 'wb') as f:
                                    f.write(response.content)

                                print('PDF downloaded and saved as:', final_output_path)
                                data = {
                                    "Booking Number": booking_number_str,
                                    "Status": "Completed",
                                    "Date/Time": datetime.now(),
                                }

                                add_data(data)
                            except requests.RequestException as e:
                                print('Error while downloading PDF:', e)
                                data = {
                                    "Booking Number": booking_number,
                                    "Error": f"Error while downloading PDF: PL",
                                    "Date/Time": datetime.now(),
                                }
                                add_data(data)
                                return False
                        else:
                            print("PDF URL or cookies not captured.")
                            data = {
                                "Booking Number": booking_number,
                                "Error": f"Error while downloading PDF: PL",
                                "Date/Time": datetime.now(),
                            }
                            add_data(data)
                            return False
                    except Exception as e:
                        print("Error during invoice creation:", e)
                        return False
            else:
                data = {
                    "Booking Number": booking_number,
                    "Error": f"Booking number not found",
                    "Date/Time": datetime.now(),
                }
                add_data(data)
                return False
    finally:
        # driver.quit()
        print("completed")


# Choose file
filetypes = (('excel files', '*.xls'), ('excel files', '*.xlsx'), ('excel files', '*.ods'))
filename = filedialog.askopenfilename(
    title='Open excel',
    initialdir="/",
    filetypes=filetypes
)

df = pd.read_excel(filename)
ci_numbers = df['CI number']
booking_numbers = df['Booking Number']
country_values = df['Country']
category_values = df['Category']
# Debug
# ci_number = ci_numbers.iloc[0]
# print("Sample CI:", ci_number, type(ci_number))

# def test_entry_bot():
#     try:
#         user = entry.get()
#         passw = entry1.get()
#
#         status_label = tk.Label(app, text="")
#         status_label.grid(row=4, column=0, columnspan=4)
#         app.update()
#         # Initialize Excel application
#         excel = win32.Dispatch('Excel.Application')
#         excel.Visible = False  # Set to True if you want Excel to be visible during execution
#
#         for booking_number in booking_numbers:
#             invoice_date, invoice_number, inv_desc, hsn_code = scrape_invoice_number(ci_number, user, passw)
#             gtn(booking_number, country_value, ci_number, invoice_date, invoice_number, inv_desc, hsn_code)
#
#         app.destroy()
#     except Exception as e:
#         with open('error_log.txt', 'a') as f:
#             f.write(f"Error: {str(e)}\n")
#             f.write(traceback.format_exc())


def test_entry_bot():
    try:
        user = entry.get()
        passw = entry1.get()

        for i in range(len(booking_numbers)):
            booking_number = booking_numbers[i]
            ci_number = ci_numbers[i]
            country = country_values[i]
            category = category_values[i]

            # Skip empty rows
            if pd.isna(booking_number) or pd.isna(ci_number):
                continue

            ci_number = str(ci_number).rstrip('.0')

            invoice_date, invoice_number, inv_desc_final, hsn_code_final, fob_price = scrape_invoice_number(
                ci_number, user, passw
            )

            gtn(
                booking_number,
                country,
                ci_number,
                invoice_date,
                invoice_number,
                inv_desc_final,
                hsn_code_final,
                fob_price,
                category
            )

        # app.destroy()

    except Exception as e:
        with open('error_log.txt', 'a') as f:
            f.write(f"Error: {str(e)}\n")
            f.write(traceback.format_exc())


def toggle_password():
    if show_password_var.get():
        entry1.config(show="")  # Show password
    else:
        entry1.config(show="*")  # Hide password


app = tk.Tk()
app.geometry("500x100")
app.title("PVH - USA DOCUMENT AUTOMATION")

label = tk.Label(app, text="Username")
label.grid(row=0, column=0)
entry = tk.Entry(app)
entry.grid(row=0, column=1)

label1 = tk.Label(app, text="Password")
label1.grid(row=0, column=2)
entry1 = tk.Entry(app, show="*")
entry1.grid(row=0, column=3)

show_password_var = tk.BooleanVar()
show_password_check = tk.Checkbutton(app, text="Show", variable=show_password_var, command=toggle_password)
show_password_check.grid(row=0, column=4)

button = tk.Button(app, text="Run Bot", command=test_entry_bot, width=10)
button.grid(row=3, column=1, columnspan=4)
app.mainloop()
