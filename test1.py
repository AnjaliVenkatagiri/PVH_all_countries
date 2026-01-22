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
from openpyxl.styles import Alignment
from openpyxl.drawing.image import Image
import tkinter as tk
import win32com.client as win32
import os
import shutil
import openpyxl
from PyPDF2 import PdfReader, PdfWriter
from sheetfu import SpreadsheetApp, Table

# from webdriver_manager.chrome import ChromeDriverManager

warnings.filterwarnings("ignore", message="wmf image format is not supported", category=UserWarning)


#
def add_data(data):
    print(data)
    sa = SpreadsheetApp('botsservers-ae58bde0b9a5.json')
    spreadsheet = sa.open_by_id('1DUALWUvuJY89FPyjxzTv_6vj66wohceTChELc7Z7Zn8')
    sheet = spreadsheet.get_sheet_by_name('Sheet1')
    data_range = sheet.get_data_range()
    if "Date" in data and data["Date"] is not None:
        # Convert date to a string in the format YYYY-MM-DD
        data["Date"] = data["Date/Time"].strftime('%d-%m-%Y %H:%M:%S')

    # print(data)
    table = Table(data_range)
    table.add_one(data)
    table.commit()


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
        username = wait.until(ec.presence_of_element_located((By.ID, 'username')))
        username.send_keys(user)
        password = driver.find_element(By.ID, "password")
        password.send_keys(passw)
        driver.find_element(By.ID, 'savebutton').click()
        time.sleep(2)
        handles = [driver.current_window_handle]
        driver.execute_script(
            "javascript:openMenuPage('null' , 'LG - Shahi Logistics Pre Shipment' , '10360' , 'F' , 'Applications'  );")
        for i in driver.window_handles:
            if i not in handles:
                driver.switch_to.window(i)
                break
        handles.append(driver.current_window_handle)
        driver.execute_script(
            f"javascript:openAccessPage('http://f1pla-production02.shahi.co.in:8080/ShahiLogisticsDiv/shahiwebpages/MvxExp/PRE/division.action?appName=LGPRE' , 'Logistic Logistics Pre Shipment    -  (Division)' , '12828' , 'R' , '{user}', 'N', '50015135', 'N'); ")
        for i in driver.window_handles:
            if i not in handles:
                driver.switch_to.window(i)
                break
        time.sleep(5)
        ci_number = str(ci_number)  # Convert to string
        if '.' in ci_number:
            ci_number = ci_number.rstrip('0').rstrip('.')  # Remove trailing zeros and the decimal point if needed
        print(ci_number)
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
        ci_no.send_keys(ci_number)

        # Go
        go_button = driver.find_element(By.ID, 'searchId')
        go_button.click()
        time.sleep(2)
        invoice_number = driver.find_element(By.ID, 'excs_inv_no').get_attribute("value")
        print(invoice_number)
        invoice_date = driver.find_element(By.CSS_SELECTOR, "#inv_date").get_attribute("value")
        print(invoice_date)
        time.sleep(2)
        inv_desc = ""  # Initialize to avoid "referenced before assignment"
        hsn_code = ""  # Initialize to avoid "referenced before assignment"
        invoice_date = ""  # Also initialize in case scraping fails
        try:
            # COLINE/GST
            co_line = driver.find_element(By.XPATH, '//*[@id="ui-id-5"]/span')
            co_line.click()
            time.sleep(10)
            # Find all tables with id="tablea"
            tables = driver.find_elements("id", "tablea")  # find_elements returns a list
            for idx, table in enumerate(tables, start=1):
                # Find header row
                headers = table.find_elements("tag name", "th")
                header_texts = [h.text.strip() for h in headers]

                if "Inv Desc" in header_texts and "HSN Code" in header_texts:
                    # Find all data rows (skip header)
                    rows = table.find_elements("tag name", "tr")[1:]  # skip header row
                    if rows:
                        first_row = rows[0]
                        cells = first_row.find_elements("tag name", "td")

                        # Get indices dynamically
                        inv_desc_idx = header_texts.index("Inv Desc")
                        hsn_code_idx = header_texts.index("HSN Code")

                        inv_desc = cells[inv_desc_idx].text.strip()
                        hsn_code = cells[hsn_code_idx].text.strip()

                        print(f"Table {idx}: Inv Desc = {inv_desc}, HSN Code = {hsn_code}")
        except Exception as e:
            print(e)
        return invoice_date, invoice_number, inv_desc, hsn_code
    except Exception as e:
        print(e)


# scrape_invoice_number("3725023499", "99901207", "99901207")

def gtn(booking_number, workbook_cci, workbook_ctpat, workbook_ckj, format_value, country_value, ci_numbers, invoice_date, invoice_number, inv_desc, hsn_code):
    service = Service()
    options = Options()
    # options.add_argument("--headless")
    # options.add_argument("--no-sandbox")
    # options.add_argument("--window-size=1280,720")
    # options.add_argument("--disable-gpu")
    # options.add_argument("--remote-debugging-port=9222")
    seleniumwire_options = {
        'disable_capture': True,  # ⬅ CRITICAL
        'verify_ssl': False
    }
    options.add_experimental_option('detach', True)
    # Use webdriver_manager to automatically download the correct version of ChromeDriver
    # service = Service(ChromeDriverManager().install())
    driver = wire_webdriver.Chrome(service=service, options=options, seleniumwire_options=seleniumwire_options)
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
                print("Invoice Issue Date:", invoice_issue_date)
                print("Total Amount:", total_amount)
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
                                bank_name = driver.find_element(
                                    By.XPATH,
                                    "//input[@type='hidden' and @value='BankName']/following::input[contains(@name,'propertyValue')][1]"
                                )
                                bank_name.clear()
                                bank_name.send_keys('ICICI BANK LTD.,')
                                time.sleep(0.5)
                                vendor_invoice_number = driver.find_element(
                                    By.XPATH,
                                    "//input[@type='hidden' and @value='VendorInvoiceNumber']/following::input[contains(@name,'propertyValue')][1]"
                                )
                                vendor_invoice_number.clear()
                                vendor_invoice_number.send_keys(ci_numbers[0])  # pass ci_number_a
                                time.sleep(0.5)
                                swift_number = driver.find_element(
                                    By.XPATH,
                                    "//input[@value='SwiftNo']/ancestor::tr/following-sibling::tr[1]/td[last()]//input"
                                )
                                swift_number.clear()
                                swift_number.send_keys('ICICINBBCTS ,')  # pass ci_number_a
                                time.sleep(0.5)
                                bank_address_3 = driver.find_element(
                                    By.XPATH,
                                    "//input[@value='BankAddress3']/ancestor::tr/following-sibling::tr[1]/td[1]//input"
                                )
                                bank_address_3.clear()
                                bank_address_3.send_keys(
                                    "SCO 104-105, SECTOR 16,\n"
                                    "FARIDABAD-121002\n"
                                    "IFSC CODE : ICIC0000083,\n"
                                    "ACCOUNT NUMBER : 000706001289,"
                                )
                                time.sleep(0.5)
                                statement_text = f""" Description: {inv_desc}
                                                      HS code is : {hsn_code}
                                                      GST INV#: {invoice_number}
                                                      DT: {invoice_date}	
                                                  """
                                statement_text_europe = f"""
                                Statement on Origin:
                                The exporter SHAHI EXPORTS PVT. LTD. (REX# INREX0588085481TC019) of the products covered by this document
                                declares that, except where otherwise clearly indicated, these products are of Indian preferential origin
                                according to rules of origin of the Generalised System of Preferences of the European Union and that the
                                origin criterion met is "W" and HS code is : {hsn_code}.
                                EORI: (NL805768713)
                                Description: {inv_desc}
                                GST INV#: {invoice_number}
                                DT: {invoice_date}
                                """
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
                                checkbox_table = wait.until(
                                    ec.presence_of_element_located(
                                        (By.XPATH, "//table[contains(@class,'pagecolor')]")
                                    )
                                )
                                rows = checkbox_table.find_elements(By.XPATH, ".//tr")
                                for row in rows:
                                    try:
                                        # get font text safely
                                        font_elements = row.find_elements(By.TAG_NAME, "font")
                                        if not font_elements:
                                            continue
                                        cell_text = font_elements[0].text.strip().upper()
                                        # check required texts
                                        if "PACKING LIST COPY." in cell_text or "PACKING SUMMARY COPY." in cell_text:
                                            checkbox = row.find_element(By.XPATH, ".//input[@type='checkbox']")
                                            if not checkbox.is_selected():
                                                driver.execute_script("arguments[0].click();", checkbox)
                                                print(f"Clicked checkbox for: {cell_text}")
                                    except NoSuchElementException:
                                        continue
                                packing_method = wait.until(
                                    ec.element_to_be_clickable((By.ID, "CommercialInvoice_packingMethod")))
                                Select(packing_method).select_by_value("CT")
                                time.sleep(8)
                                try:
                                    parent_element = wait.until(ec.presence_of_element_located(
                                        (By.XPATH, '//td/a[contains(@href, "jumpToStep(\'Review\')")]')))
                                    preview_terms_link = parent_element.find_element(By.XPATH,
                                                                                     './span[contains(text(), "Preview")]')
                                    driver.execute_script("arguments[0].scrollIntoView({block:'center'});",
                                                          preview_terms_link)
                                    time.sleep(1)
                                    driver.execute_script("arguments[0].click();", preview_terms_link)
                                    preview_terms_link.click()
                                    print("Clicked on 'Preview'.")
                                except NoSuchElementException:
                                    print("Could not find 'Preview' link.")
                                    return False
                                time.sleep(5)
                                # validate_button = driver.find_element(By.XPATH, "//input[@value='Validate']")
                                # driver.execute_script("arguments[0].click();", validate_button)
                                # time.sleep(10)
                                # approve_button = driver.find_element(By.XPATH,
                                #                                      '//*[@id="sqeIdDivContent"]/form/table[2]/tbody/tr/td[2]/table/tbody/tr/td[2]/table/tbody/tr/td[1]/input')
                                # driver.execute_script("arguments[0].click();", approve_button)
                                # time.sleep(5)
                                # ok_button = driver.find_element(By.XPATH,
                                #                                 '//*[@id="PasswordSignDoc"]/table/tbody/tr[3]/td/table/tbody/tr/td[3]/table/tbody/tr/td[1]/input')
                                # driver.execute_script("arguments[0].click();", ok_button)
                                # time.sleep(5)
                                # driver.switch_to.alert.accept()
                                time.sleep(5)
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
                                # inv_date
                                inv_date_text = driver.find_element(By.XPATH,
                                                                    '//*[@id="sqeIdDivContent"]/form/table[7]/tbody/tr/td[2]/table/tbody/tr[2]/td[2]')
                                inv_date = inv_date_text.text
                                parsed_date = datetime.strptime(inv_date, "%Y-%m-%d")
                                formatted_issue_date = parsed_date.strftime("%d-%b-%y")
                                print("Inv value:", formatted_issue_date)
                                # Net and Gross values
                                gross = driver.find_element(By.XPATH,
                                                            '//*[@id="sqeIdDivContent"]/form/table[20]/tbody/tr/td[2]/table/tbody/tr[2]/td[2]')
                                gross_value = gross.text.replace("KILOGRAMS", "KGS")
                                print(gross_value)
                                # net
                                net = driver.find_element(By.XPATH,
                                                          '//*[@id="sqeIdDivContent"]/form/table[20]/tbody/tr/td[2]/table/tbody/tr[2]/td[5]')
                                net_value = net.text.replace("KILOGRAMS", "KGS")
                                print(net_value)
                                # SA number
                                sa_number = driver.find_element(By.XPATH,
                                                                '//*[@id="sqeIdDivContent"]/form/table[7]/tbody/tr/td[2]/table/tbody/tr[9]/td[5]/font')
                                sa_value = sa_number.text
                                print(sa_value)
                                td_element_value = ""
                                # manufacture address
                                table = driver.find_element(By.XPATH,
                                                            '//*[@id="sqeIdDivContent"]/form/table[13]/tbody/tr/td[2]/table/tbody/tr[2]/td[1]/table')
                                tbody = table.find_element(By.TAG_NAME, 'tbody')
                                tr_elements = tbody.find_elements(By.TAG_NAME, 'tr')
                                for tr in tr_elements:
                                    td_element = tr.find_element(By.TAG_NAME, 'td')
                                    td_element_value += td_element.text.strip() + "\n"
                                    print(td_element_value)
                                time.sleep(3)
                                # CCI
                                sheet_cci = workbook_cci['CCI']
                                for cell in ['H3', 'G60', 'D65', 'G73', 'H73']:
                                    sheet_cci[cell].alignment = Alignment(horizontal='center', vertical='top',
                                                                          wrap_text=True)
                                if not sheet_cci['H3'].value:
                                    sheet_cci['H3'] = formatted_issue_date
                                if not sheet_cci['D65'].value:
                                    sheet_cci['D65'] = sa_value
                                if not sheet_cci['A74'].value:
                                    sheet_cci['A74'] = booking_number_str
                                if not sheet_cci['A81'].value:
                                    sheet_cci['A81'].alignment = Alignment(wrap_text=True)
                                    sheet_cci['A81'] = td_element_value
                                if not sheet_cci['G73'].value:
                                    sheet_cci['G73'] = net_value
                                if not sheet_cci['H73'].value:
                                    sheet_cci['H73'] = gross_value
                                try:
                                    # CTPAT
                                    if format_value == 'PVH':
                                        sheet_ctpat = workbook_ctpat['TOMMY format']
                                        for cell in ['C21', 'D21', 'E6']:
                                            sheet_ctpat[cell].alignment = Alignment(horizontal='center', vertical='top',
                                                                                    wrap_text=True)
                                        if not sheet_ctpat['E6'].value:
                                            sheet_ctpat['E6'] = sa_value
                                    elif format_value == 'CKJ':
                                        # CKJ
                                        sheet_ckj = workbook_ckj['CKJ FORMAT']
                                        for cell in ['C20', 'D20', 'E7']:
                                            sheet_ckj[cell].alignment = Alignment(horizontal='center', vertical='top',
                                                                                  wrap_text=True)
                                        if not sheet_ckj['E7'].value:
                                            sheet_ckj['E7'] = sa_value
                                except Exception as e:
                                    print("Error:", e)
                                time.sleep(8)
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

                                        final_output_path = f'D:/Renamed-PDF/{booking_number_str}-{ci_numbers[0]}-INV.pdf'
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
                                item_qty = 0
                                pkg_count = 0
                                volume = 0
                                net_weight = 0
                                gross_weight = 0
                                # scrape required data
                                # Wait for all tables to load
                                tables = wait.until(ec.presence_of_all_elements_located((By.TAG_NAME, "table")))
                                target_table = None
                                for table in tables:
                                    try:
                                        headers = table.find_elements(By.TAG_NAME, "td")
                                        for header in headers:
                                            if "PO #" in header.text and "Item Qty" in header.text:
                                                target_table = table
                                                break
                                        if target_table:
                                            break
                                    except:
                                        continue

                                if target_table is not None:
                                    # Extract all rows
                                    rows = target_table.find_elements(By.TAG_NAME, "tr")

                                    # Last row is the Totals row
                                    totals_row = rows[-1]
                                    columns = totals_row.find_elements(By.TAG_NAME, "td")

                                    # Extract values
                                    item_qty = columns[2].text.strip().replace(",", "")
                                    pkg_count = columns[3].text.strip().replace(",", "")
                                    net_weight = columns[5].text.strip().replace(",", "")
                                    gross_weight = columns[6].text.strip().replace(",", "")
                                    volume = columns[8].text.strip().replace(",", "")

                                    # Print values
                                    print("Item Qty:", item_qty)
                                    print("Pkg Count:", pkg_count)
                                    print("Net Weight:", net_weight)
                                    print("Gross Weight:", gross_weight)
                                    print("Volume:", volume)
                                    time.sleep(5)
                                else:
                                    print("Target table not found.")
                                    return item_qty, pkg_count, volume, total_amount, net_weight, gross_weight

                                time.sleep(7)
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
                                            f'D:/Renamed-PDF/{booking_number_str}-{ci_numbers[0]}-PL.pdf')
                                        with open(final_output_path, 'wb') as f:
                                            f.write(response.content)

                                        print('PDF downloaded and saved as:', final_output_path)
                                        return item_qty, pkg_count, volume, total_amount, net_weight, gross_weight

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
                        # Net and Gross values
                        gross = driver.find_element(By.XPATH,
                                                    '//*[@id="sqeIdDivContent"]/form/table[20]/tbody/tr/td[2]/table/tbody/tr[2]/td[2]')
                        gross_value = gross.text.replace("KILOGRAMS", "KGS")
                        print(gross_value)
                        # net
                        net = driver.find_element(By.XPATH,
                                                  '//*[@id="sqeIdDivContent"]/form/table[20]/tbody/tr/td[2]/table/tbody/tr[2]/td[5]')
                        net_value = net.text.replace("KILOGRAMS", "KGS")
                        print(net_value)
                        # SA number
                        sa_number = driver.find_element(By.XPATH,
                                                        '//*[@id="sqeIdDivContent"]/form/table[7]/tbody/tr/td[2]/table/tbody/tr[9]/td[5]/font')
                        sa_value = sa_number.text
                        print(sa_value)
                        td_element_value = ""
                        # manufacture address
                        table = driver.find_element(By.XPATH,
                                                    '//*[@id="sqeIdDivContent"]/form/table[13]/tbody/tr/td[2]/table/tbody/tr[2]/td[1]/table')
                        tbody = table.find_element(By.TAG_NAME, 'tbody')
                        tr_elements = tbody.find_elements(By.TAG_NAME, 'tr')
                        for tr in tr_elements:
                            td_element = tr.find_element(By.TAG_NAME, 'td')
                            td_element_value += td_element.text.strip() + "\n"
                            print(td_element_value)
                        time.sleep(3)
                        # CCI
                        sheet_cci = workbook_cci['CCI']
                        for cell in ['H3', 'G60', 'D65', 'G73', 'H73']:
                            sheet_cci[cell].alignment = Alignment(horizontal='center', vertical='top', wrap_text=True)
                        if not sheet_cci['H3'].value:
                            sheet_cci['H3'] = formatted_issue_date
                        if not sheet_cci['D65'].value:
                            sheet_cci['D65'] = sa_value
                        if not sheet_cci['A74'].value:
                            sheet_cci['A74'] = booking_number_str
                        if not sheet_cci['A81'].value:
                            sheet_cci['A81'].alignment = Alignment(wrap_text=True)
                            sheet_cci['A81'] = td_element_value
                        if not sheet_cci['G73'].value:
                            sheet_cci['G73'] = net_value
                        if not sheet_cci['H73'].value:
                            sheet_cci['H73'] = gross_value
                        try:
                            # CTPAT
                            if format_value == 'PVH':
                                sheet_ctpat = workbook_ctpat['TOMMY format']
                                for cell in ['C21', 'D21', 'E6']:
                                    sheet_ctpat[cell].alignment = Alignment(horizontal='center', vertical='top',
                                                                            wrap_text=True)
                                if not sheet_ctpat['E6'].value:
                                    sheet_ctpat['E6'] = sa_value
                            elif format_value == 'CKJ':
                                # CKJ
                                sheet_ckj = workbook_ckj['CKJ FORMAT']
                                for cell in ['C20', 'D20', 'E7']:
                                    sheet_ckj[cell].alignment = Alignment(horizontal='center', vertical='top',
                                                                          wrap_text=True)
                                if not sheet_ckj['E7'].value:
                                    sheet_ckj['E7'] = sa_value
                        except Exception as e:
                            print("Error:", e)
                        time.sleep(8)
                        # to download the Commercial Invoice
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

                                final_output_path = f'D:/Renamed-PDF/{booking_number_str}-{ci_numbers[0]}-INV.pdf'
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
                        # scrape required data
                        item_qty = 0
                        pkg_count = 0
                        volume = 0
                        net_weight = 0
                        gross_weight = 0
                        # scrape required data
                        # Wait for all tables to load
                        tables = wait.until(ec.presence_of_all_elements_located((By.TAG_NAME, "table")))
                        target_table = None
                        for table in tables:
                            try:
                                headers = table.find_elements(By.TAG_NAME, "td")
                                for header in headers:
                                    if "PO #" in header.text and "Item Qty" in header.text:
                                        target_table = table
                                        break
                                if target_table:
                                    break
                            except:
                                continue

                        if target_table is not None:
                            # Extract all rows
                            rows = target_table.find_elements(By.TAG_NAME, "tr")

                            # Last row is the Totals row
                            totals_row = rows[-1]
                            columns = totals_row.find_elements(By.TAG_NAME, "td")

                            # Extract values
                            item_qty = columns[2].text.strip().replace(",", "")
                            pkg_count = columns[3].text.strip().replace(",", "")
                            net_weight = columns[5].text.strip().replace(",", "")
                            gross_weight = columns[6].text.strip().replace(",", "")
                            volume = columns[8].text.strip().replace(",", "")

                            # Print values
                            print("Item Qty:", item_qty)
                            print("Pkg Count:", pkg_count)
                            print("Net Weight:", net_weight)
                            print("Gross Weight:", gross_weight)
                            print("Volume:", volume)
                            time.sleep(5)
                        else:
                            print("Target table not found.")
                            return item_qty, pkg_count, volume, total_amount, net_weight, gross_weight
                        time.sleep(7)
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
                                final_output_path = Path(f'D:/Renamed-PDF/{booking_number_str}-{ci_numbers[0]}-PL.pdf')
                                with open(final_output_path, 'wb') as f:
                                    f.write(response.content)
                                print('PDF downloaded and saved as:', final_output_path)
                                return item_qty, pkg_count, volume, total_amount, net_weight, gross_weight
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
                        print("Error during invoice data extraction:", e)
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
                        bank_name = driver.find_element(
                            By.XPATH,
                            "//input[@type='hidden' and @value='BankName']/following::input[contains(@name,'propertyValue')][1]"
                        )
                        bank_name.clear()
                        bank_name.send_keys('ICICI BANK LTD.,')
                        time.sleep(0.5)
                        vendor_invoice_number = driver.find_element(
                            By.XPATH,
                            "//input[@type='hidden' and @value='VendorInvoiceNumber']/following::input[contains(@name,'propertyValue')][1]"
                        )
                        vendor_invoice_number.clear()
                        vendor_invoice_number.send_keys(ci_numbers[0])  # pass ci_number_a
                        time.sleep(0.5)
                        swift_number = driver.find_element(
                            By.XPATH,
                            "//input[@value='SwiftNo']/ancestor::tr/following-sibling::tr[1]/td[last()]//input"
                        )
                        swift_number.send_keys('ICICINBBCTS ,')  # pass ci_number_a
                        time.sleep(0.5)
                        bank_address_3 = driver.find_element(
                            By.XPATH,
                            "//input[@value='BankAddress3']/ancestor::tr/following-sibling::tr[1]/td[1]//input"
                        )
                        bank_address_3.clear()
                        bank_address_3.send_keys(
                            "SCO 104-105, SECTOR 16,\n"
                            "FARIDABAD-121002\n"
                            "IFSC CODE : ICIC0000083,\n"
                            "ACCOUNT NUMBER : 000706001289,"
                        )
                        time.sleep(0.5)
                        statement_text = f""" Description: {inv_desc}
                                                                             HS code is : {hsn_code}
                                                                             GST INV#: {invoice_number}
                                                                             DT: {invoice_date}	
                                                                         """
                        statement_text_europe = f"""
                                                       Statement on Origin:
                                                       The exporter SHAHI EXPORTS PVT. LTD. (REX# INREX0588085481TC019) of the products covered by this document
                                                       declares that, except where otherwise clearly indicated, these products are of Indian preferential origin
                                                       according to rules of origin of the Generalised System of Preferences of the European Union and that the
                                                       origin criterion met is "W" and HS code is : {hsn_code}.
                                                       EORI: (NL805768713)
                                                       Description: {inv_desc}
                                                       GST INV#: {invoice_number}
                                                       DT: {invoice_date}
                                                       """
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
                        checkbox_table = wait.until(
                            ec.presence_of_element_located(
                                (By.XPATH, "//table[contains(@class,'pagecolor')]")
                            )
                        )
                        rows = checkbox_table.find_elements(By.XPATH, ".//tr")
                        for row in rows:
                            try:
                                # get font text safely
                                font_elements = row.find_elements(By.TAG_NAME, "font")
                                if not font_elements:
                                    continue
                                cell_text = font_elements[0].text.strip().upper()
                                # check required texts
                                if "PACKING LIST COPY." in cell_text or "PACKING SUMMARY COPY." in cell_text:
                                    checkbox = row.find_element(By.XPATH, ".//input[@type='checkbox']")

                                    if not checkbox.is_selected():
                                        driver.execute_script("arguments[0].click();", checkbox)
                                        print(f"Clicked checkbox for: {cell_text}")
                            except NoSuchElementException:
                                continue
                        packing_method = wait.until(
                            ec.element_to_be_clickable((By.ID, "CommercialInvoice_packingMethod")))
                        Select(packing_method).select_by_value("CT")
                        time.sleep(8)
                        try:
                            parent_element = wait.until(ec.presence_of_element_located(
                                (By.XPATH, '//td/a[contains(@href, "jumpToStep(\'Review\')")]')))
                            preview_terms_link = parent_element.find_element(By.XPATH,
                                                                             './span[contains(text(), "Preview")]')
                            driver.execute_script("arguments[0].scrollIntoView({block:'center'});",
                                                  preview_terms_link)
                            time.sleep(1)
                            driver.execute_script("arguments[0].click();", preview_terms_link)
                            preview_terms_link.click()
                            print("Clicked on 'Preview'.")
                        except NoSuchElementException:
                            print("Could not find 'Preview' link.")
                            return False
                        time.sleep(5)
                        # validate_button = driver.find_element(By.XPATH, "//input[@value='Validate']")
                        # driver.execute_script("arguments[0].click();", validate_button)
                        # time.sleep(10)
                        # approve_button = driver.find_element(By.XPATH, '//*[@id="sqeIdDivContent"]/form/table[2]/tbody/tr/td[2]/table/tbody/tr/td[2]/table/tbody/tr/td[1]/input')
                        # driver.execute_script("arguments[0].click();", approve_button)
                        # time.sleep(5)
                        # ok_button = driver.find_element(By.XPATH, '//*[@id="PasswordSignDoc"]/table/tbody/tr[3]/td/table/tbody/tr/td[3]/table/tbody/tr/td[1]/input')
                        # driver.execute_script("arguments[0].click();", ok_button)
                        # time.sleep(5)
                        # driver.switch_to.alert.accept()
                        time.sleep(5)
                        # again go to invoice number search
                        applications_link = wait.until(ec.element_to_be_clickable((By.ID, 'navmenu__applications')))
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
                            inv_number = wait.until(ec.element_to_be_clickable((By.XPATH, "//a[contains(@href, 'PageResolver.jsp?pageResolverType=OrdersViewDocumentResolver')]")))
                            action_chains = ActionChains(driver)
                            action_chains.double_click(inv_number).perform()
                        except NoSuchElementException:
                            print("Element not found")
                        time.sleep(3)
                        # inv_date
                        inv_date_text = driver.find_element(By.XPATH,
                                                            '//*[@id="sqeIdDivContent"]/form/table[7]/tbody/tr/td[2]/table/tbody/tr[2]/td[2]')
                        inv_date = inv_date_text.text
                        parsed_date = datetime.strptime(inv_date, "%Y-%m-%d")
                        formatted_issue_date = parsed_date.strftime("%d-%b-%y")
                        print("Inv value:", formatted_issue_date)
                        # Net and Gross values
                        gross = driver.find_element(By.XPATH,
                                                    '//*[@id="sqeIdDivContent"]/form/table[20]/tbody/tr/td[2]/table/tbody/tr[2]/td[2]')
                        gross_value = gross.text.replace("KILOGRAMS", "KGS")
                        print(gross_value)
                        # net
                        net = driver.find_element(By.XPATH,
                                                  '//*[@id="sqeIdDivContent"]/form/table[20]/tbody/tr/td[2]/table/tbody/tr[2]/td[5]')
                        net_value = net.text.replace("KILOGRAMS", "KGS")
                        print(net_value)
                        # SA number
                        sa_number = driver.find_element(By.XPATH,
                                                        '//*[@id="sqeIdDivContent"]/form/table[7]/tbody/tr/td[2]/table/tbody/tr[9]/td[5]/font')
                        sa_value = sa_number.text
                        print(sa_value)
                        td_element_value = ""
                        # manufacture address
                        table = driver.find_element(By.XPATH,
                                                    '//*[@id="sqeIdDivContent"]/form/table[13]/tbody/tr/td[2]/table/tbody/tr[2]/td[1]/table')
                        tbody = table.find_element(By.TAG_NAME, 'tbody')
                        tr_elements = tbody.find_elements(By.TAG_NAME, 'tr')
                        for tr in tr_elements:
                            td_element = tr.find_element(By.TAG_NAME, 'td')
                            td_element_value += td_element.text.strip() + "\n"
                            print(td_element_value)
                        time.sleep(3)
                        # CCI
                        sheet_cci = workbook_cci['CCI']
                        for cell in ['H3', 'G60', 'D65', 'G73', 'H73']:
                            sheet_cci[cell].alignment = Alignment(horizontal='center', vertical='top', wrap_text=True)
                        if not sheet_cci['H3'].value:
                            sheet_cci['H3'] = formatted_issue_date
                        if not sheet_cci['D65'].value:
                            sheet_cci['D65'] = sa_value
                        if not sheet_cci['A74'].value:
                            sheet_cci['A74'] = booking_number_str
                        if not sheet_cci['A81'].value:
                            sheet_cci['A81'].alignment = Alignment(wrap_text=True)
                            sheet_cci['A81'] = td_element_value
                        if not sheet_cci['G73'].value:
                            sheet_cci['G73'] = net_value
                        if not sheet_cci['H73'].value:
                            sheet_cci['H73'] = gross_value
                        try:
                            # CTPAT
                            if format_value == 'PVH':
                                sheet_ctpat = workbook_ctpat['TOMMY format']
                                for cell in ['C21', 'D21', 'E6']:
                                    sheet_ctpat[cell].alignment = Alignment(horizontal='center', vertical='top',
                                                                            wrap_text=True)
                                if not sheet_ctpat['E6'].value:
                                    sheet_ctpat['E6'] = sa_value
                            elif format_value == 'CKJ':
                                # CKJ
                                sheet_ckj = workbook_ckj['CKJ FORMAT']
                                for cell in ['C20', 'D20', 'E7']:
                                    sheet_ckj[cell].alignment = Alignment(horizontal='center', vertical='top',
                                                                          wrap_text=True)
                                if not sheet_ckj['E7'].value:
                                    sheet_ckj['E7'] = sa_value
                        except Exception as e:
                            print("Error:", e)
                        time.sleep(8)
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

                                final_output_path = f'D:/Renamed-PDF/{booking_number_str}-{ci_numbers[0]}-INV.pdf'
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
                        # scrape required data
                        item_qty = 0
                        pkg_count = 0
                        volume = 0
                        net_weight = 0
                        gross_weight = 0
                        # scrape required data
                        # Wait for all tables to load
                        tables = wait.until(ec.presence_of_all_elements_located((By.TAG_NAME, "table")))
                        target_table = None
                        for table in tables:
                            try:
                                headers = table.find_elements(By.TAG_NAME, "td")
                                for header in headers:
                                    if "PO #" in header.text and "Item Qty" in header.text:
                                        target_table = table
                                        break
                                if target_table:
                                    break
                            except:
                                continue
                        if target_table is not None:
                            # Extract all rows
                            rows = target_table.find_elements(By.TAG_NAME, "tr")

                            # Last row is the Totals row
                            totals_row = rows[-1]
                            columns = totals_row.find_elements(By.TAG_NAME, "td")

                            # Extract values
                            item_qty = columns[2].text.strip().replace(",", "")
                            pkg_count = columns[3].text.strip().replace(",", "")
                            net_weight = columns[5].text.strip().replace(",", "")
                            gross_weight = columns[6].text.strip().replace(",", "")
                            volume = columns[8].text.strip().replace(",", "")
                            # Print values
                            print("Item Qty:", item_qty)
                            print("Pkg Count:", pkg_count)
                            print("Net Weight:", net_weight)
                            print("Gross Weight:", gross_weight)
                            print("Volume:", volume)
                            time.sleep(5)
                        else:
                            print("Target table not found.")
                            return item_qty, pkg_count, volume, total_amount, net_weight, gross_weight
                        time.sleep(7)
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
                                final_output_path = Path(f'D:/Renamed-PDF/{booking_number_str}-{ci_numbers[0]}-PL.pdf')
                                with open(final_output_path, 'wb') as f:
                                    f.write(response.content)

                                print('PDF downloaded and saved as:', final_output_path)
                                return item_qty, pkg_count, volume, total_amount, net_weight, gross_weight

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


def scraping(user, passw, ci_number, workbook_cci, workbook_ctpat, workbook_ckj, file_path_ckj, file_path_cci,
             format_value, file_path_ctpat, booking_number):
    service = Service()
    options = Options()
    # options.add_argument("--headless")
    # options.add_argument("--no-sandbox")
    # options.add_argument("--window-size=1280,720")
    # options.add_argument("--disable-gpu")
    # options.add_experimental_option('detach', True)
    driver = selenium_webdriver.Chrome(service=service, options=options)
    wait = WebDriverWait(driver, 10)
    try:
        driver.get("http://intranetn.shahi.co.in:8080/ShahiExportIntranet/login")
        username = wait.until(ec.presence_of_element_located((By.ID, 'username')))
        username.send_keys(user)
        password = driver.find_element(By.ID, "password")
        password.send_keys(passw)
        driver.find_element(By.ID, 'savebutton').click()
        time.sleep(2)
        handles = [driver.current_window_handle]
        driver.execute_script(
            "javascript:openMenuPage('null' , 'LG - Shahi Logistics Pre Shipment' , '10360' , 'F' , 'Applications'  );")
        for i in driver.window_handles:
            if i not in handles:
                driver.switch_to.window(i)
                break
        handles.append(driver.current_window_handle)
        driver.execute_script(
            f"javascript:openAccessPage('http://f1pla-production02.shahi.co.in:8080/ShahiLogisticsDiv/shahiwebpages/MvxExp/PRE/division.action?appName=LGPRE' , 'Logistic Logistics Pre Shipment    -  (Division)' , '12828' , 'R' , '{user}', 'N', '50015135', 'N'); ")
        for i in driver.window_handles:
            if i not in handles:
                driver.switch_to.window(i)
                break
        time.sleep(5)
        ci_number = str(ci_number)  # Convert to string
        if '.' in ci_number:
            ci_number = ci_number.rstrip('0').rstrip('.')  # Remove trailing zeros and the decimal point if needed
        print(ci_number)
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
        ci_no.send_keys(ci_number)

        # Go
        go_button = driver.find_element(By.ID, 'searchId')
        go_button.click()
        time.sleep(2)

        # Forwarder
        forwarder = driver.find_element(By.XPATH, '//*[@id="FWD_NAME"]')
        forwarder_value = forwarder.get_attribute("value").split('-')[0].strip()
        print(forwarder_value)
        # qty
        # crm_qty = driver.find_element(By.XPATH, '//*[@id="inv_qty"]')
        # crm_qty_value = crm_qty.get_attribute("value")
        # print(crm_qty_value)
        # ETD date
        etd = driver.find_element(By.XPATH, '//*[@id="etd_date"]')
        etd_value = etd.get_attribute("value")
        parsed_date = datetime.strptime(etd_value, "%d/%m/%Y")
        formatted_etd_date = parsed_date.strftime("%d-%m-%Y")
        print(formatted_etd_date)
        # loading port
        loading = driver.find_element(By.XPATH, '//*[@id="LOADING_PORT"]')
        loading_value = loading.get_attribute("value")
        print(loading_value)
        img = driver.find_element(By.XPATH,
                                  '//*[@id="tab1"]/table/tbody/tr[1]/td/table/tbody/tr[3]/td[10]/a/img')
        driver.execute_script("arguments[0].click();", img)
        iframe = driver.find_element(By.ID, 'handlefrm')
        driver.switch_to.frame(iframe)
        input_field = driver.find_element(By.XPATH, '//*[@id="unitparam"]')
        input_field.send_keys(loading_value)
        img_2 = driver.find_element(By.XPATH, '/html/body/form/div/div[1]/div/table/tbody/tr/td[3]/img')
        img_2.click()
        time.sleep(2)
        name = driver.find_element(By.XPATH,
                                   '/html/body/form/div/div[2]/div/table/tbody/tr/td/div/table/tbody/tr/td[2]')
        name_value = name.text.split('-')[0]
        print(name_value)
        close = driver.find_element(By.XPATH,
                                    '/html/body/form/div/div[2]/div/table/tbody/tr/td/div/table/tbody/tr/td[3]/img')
        driver.execute_script("arguments[0].click();", close)
        driver.switch_to.default_content()
        driver.switch_to.frame(frame)
        try:
            sheet_cci = workbook_cci['CCI']
            # Check if the cells are empty before filling them
            if not sheet_cci['D31'].value:
                # Header
                discharge = driver.find_element(By.XPATH, '//*[@id="DISCHARGE_DESC"]')
                to_value = discharge.get_attribute("value")
                print(to_value)
                sheet_cci['D31'] = to_value

            if not sheet_cci['E31'].value:
                discharge_country = driver.find_element(By.XPATH, '//*[@id="DIS_CNTRY_DESC"]')
                discharge_country_value = discharge_country.get_attribute("value")
                print(discharge_country_value)
                discharge_country_value_with_brackets = f"({discharge_country_value})"
                sheet_cci['E31'] = discharge_country_value_with_brackets

            if not sheet_cci['B31'].value:
                sheet_cci['B31'] = name_value
                driver.switch_to.default_content()
                driver.switch_to.frame(frame)
            #     picture2
            if not sheet_cci['A1'].value:
                img = Image('D:/PVH-USA/Picture2.png')
                sheet_cci.add_image(img, 'A1')
                img.anchor = 'A1'
                # picture3
            if not sheet_cci['H104'].value:
                img = Image('D:/PVH-USA/Picture3.png')
                sheet_cci.add_image(img, 'H104')
                img.anchor = 'H104'
            time.sleep(5)
            cartons = driver.find_element(By.XPATH, '//*[@id="CTNS"]')
            carton_value = cartons.get_attribute("value")
            print(carton_value)
            # gross_weight
            g_wt = driver.find_element(By.XPATH, '//*[@id="GRWT"]')
            g_wt_value = g_wt.get_attribute("value")
            print(g_wt_value)
            print("crm_GROSS.WT:", g_wt_value)
            # net_weight
            n_wt = driver.find_element(By.XPATH, '//*[@id="NETWT"]')
            n_wt_value = n_wt.get_attribute("value")
            print("crm_NET.WT:", n_wt_value)
            # FOB Value
            crm_fob = driver.find_element(By.XPATH, '//*[@id="TOT_FOB"]')
            crm_fob_value = crm_fob.get_attribute("value")
            print("Crm_FOB:", crm_fob_value)
            # COLINE/GST
            co_line = driver.find_element(By.XPATH, '//*[@id="ui-id-5"]/span')
            co_line.click()
            time.sleep(5)
            unique_texts = set()

            # Locate the table and extract data
            table = driver.find_element(By.XPATH, '//*[@id="tablea"]')
            driver.execute_script("arguments[0].scrollIntoView(true);", table)
            tbody = table.find_element(By.XPATH, '//*[@id="tablea"]/tbody[3]')
            tr_elements = tbody.find_elements(By.TAG_NAME, 'tr')  # Get all rows
            if tr_elements:
                total_row = tr_elements[-1]  # Get the last row (which contains 'Total')
                # total_quantity_cell = total_row.find_elements(By.TAG_NAME, 'td')[1]  # Get the second cell (index 1)
                total_quantity_cell = total_row.find_elements(By.TAG_NAME, 'td')[1]  # Get the second cell (index 1)
                total_quantity = total_quantity_cell.text.strip() or total_quantity_cell.get_attribute('innerText').strip()
                if not total_quantity.endswith('.0'):
                    print("Total Quantity:", total_quantity)
                else:
                    total_quantity = total_quantity.rstrip('0').rstrip('.')
                    print("Total Quantity:", total_quantity)
                # to extract the tbody[2]
                tbody = table.find_element(By.XPATH, '//*[@id="tablea"]/tbody[2]')
                tr_elements = tbody.find_elements(By.TAG_NAME, 'tr')
                print("Number of rows:", len(tr_elements))

                # Set to store unique texts
                existing_text = sheet_cci['B43'].value if sheet_cci['B43'].value else ""
                # Set to store unique descriptions
                unique_desc = set()
                price_qty_map = {}

                # Iterate through table rows
                for tr in tr_elements:
                    desc = tr.find_element(By.XPATH, '//*[@id="tab5"]//tbody/tr/td[8]').text.strip()
                    # Check if the description is not already in unique_desc and not already in existing text
                    if desc not in unique_desc and desc not in existing_text:
                        # Add the description to unique_desc
                        unique_desc.add(desc)
                    # Extract qty from hidden input element with id 'QTY_ENDORS_E'
                    qty_input = tr.find_element(By.XPATH, './/input[@name="QTY_ENDORS_E"]')
                    qty = qty_input.get_attribute('value').strip()

                    # Extract price_fc from input element with id 'PRICE_FC_E'
                    price_input = tr.find_element(By.XPATH, './/input[@name="PRICE_FC_E"]')
                    price_fc = price_input.get_attribute('value').strip()
                    # Print the extracted values
                    print("qty:", qty if qty else "No data")
                    print("price_fc:", price_fc if price_fc else "No data")
                    if qty and price_fc:  # Ensure values are not empty
                        qty = float(qty)
                        price_fc = float(price_fc)
                        # Add qty to the corresponding price in the dictionary
                        if price_fc in price_qty_map:
                            price_qty_map[price_fc] += qty
                        else:
                            price_qty_map[price_fc] = qty
                # Enable wrap text for the cells
                for cell in ['B43', 'H43', 'G43']:
                    sheet_cci[cell].alignment = Alignment(horizontal='center', vertical='top', wrap_text=True)
                new_text = existing_text + ("\n" if existing_text.strip() else "") + "\n".join(unique_desc)
                sheet_cci['B43'].alignment = Alignment(horizontal='center', vertical='top', wrap_text=True)
                sheet_cci['B43'] = new_text
                # price wise qty
                for price_fc, total_qty in price_qty_map.items():
                    # Convert total_qty to an int if it's a whole number
                    total_qty_display = int(total_qty) if total_qty.is_integer() else total_qty
                    # Convert price_fc to an int if it's a whole number
                    price_fc_display = int(price_fc) if price_fc.is_integer() else price_fc

                    print(f"price_fc: {price_fc_display}, total qty: {total_qty_display}")
                    # price_fc
                    next_row = 43
                    while sheet_cci.cell(row=next_row, column=8).value:
                        next_row += 1
                    existing_text_price = sheet_cci.cell(row=next_row, column=8).value if sheet_cci.cell(row=next_row,
                                                                                                         column=8).value else ""
                    new_text_price = existing_text_price + ("\n" if existing_text_price.strip() else "") + str(price_fc_display)
                    sheet_cci.cell(row=next_row, column=8).value = new_text_price  # Insert price in column 8
                    # qty
                    next_row = 43
                    while sheet_cci.cell(row=next_row, column=7).value:
                        next_row += 1
                    existing_text_qty = sheet_cci.cell(row=next_row, column=7).value if sheet_cci.cell(row=next_row,
                                                                                                       column=7).value else ""
                    new_text_qty = existing_text_qty + ("\n" if existing_text_qty.strip() else "") + str(total_qty_display)
                    sheet_cci.cell(row=next_row, column=7).value = new_text_qty  # Insert total qty in column 7

                tbody = table.find_element(By.XPATH, '//*[@id="tablea"]/tbody[2]')
                tr_elements = tbody.find_elements(By.TAG_NAME, 'tr')
                # print("Number of rows:", len(tr_elements))
                unique_texts = set()
                for tr in tr_elements:
                    buyer_po = tr.find_element(By.XPATH, '//*[@id="tab5"]//tbody/tr/td[5]').text.strip()
                    buyer_style = tr.find_element(By.XPATH, '//*[@id="tab5"]//tbody/tr/td[6]').text.strip()
                    # price_fc = tr.find_element(By.XPATH, '//*[@id="tab5"]//tbody/tr/td[11]').text.strip()
                    unique_texts.add((total_quantity, buyer_po, buyer_style, carton_value))
                # Calculate sum of quantities from C10 to C15
                total_quantity = 0
                total_carton = 0
                for text in unique_texts:
                    quantity = int(text[0])
                    total_quantity += quantity
                    # cartons count in CCI
                    carton_val = int(text[3])
                    total_carton += carton_val

                # Retrieve the existing value in cell G60 (if any) and add it to the total
                existing_value = sheet_cci['G60'].value or 0
                total_quantity += existing_value
                existing_value = sheet_cci['A43'].value or 0
                total_carton += existing_value
                # Put the total in cell G60
                sheet_cci['G60'] = total_quantity
                sheet_cci['A43'] = total_carton
                # Debugging: print the total quantity to verify
                print("Total Quantity:", total_quantity, "Total Carton:", total_carton)
                # Iterate over unique_texts and update sheet_cci
                for text in unique_texts:
                    print("Text from td:", text)

                    # Buyer PO
                    next_row = 7
                    while sheet_cci.cell(row=next_row, column=8).value:
                        next_row += 1
                    existing_text = sheet_cci.cell(row=next_row, column=8).value if sheet_cci.cell(row=next_row,
                                                                                                   column=8).value else ""
                    new_text = existing_text + ("\n" if existing_text.strip() else "") + text[1].strip()
                    sheet_cci.cell(row=next_row, column=8).value = new_text

                    # Buyer po number
                    next_row = 52
                    while sheet_cci.cell(row=next_row, column=2).value:
                        next_row += 1
                    existing_text = sheet_cci.cell(row=next_row, column=2).value if sheet_cci.cell(row=next_row,
                                                                                                   column=2).value else ""
                    new_text = existing_text + ("\n" if existing_text.strip() else "") + text[1].strip()
                    sheet_cci.cell(row=next_row, column=2).value = new_text

                    # Buyer Style
                    next_row = 52
                    while sheet_cci.cell(row=next_row, column=4).value:
                        next_row += 1
                    existing_text = sheet_cci.cell(row=next_row, column=4).value if sheet_cci.cell(row=next_row,
                                                                                                   column=4).value else ""
                    new_text = existing_text + ("\n" if existing_text.strip() else "") + text[2].strip()
                    sheet_cci.cell(row=next_row, column=4).value = new_text

                    # ci_numbers
                    next_row = 76
                    while sheet_cci.cell(row=next_row, column=1).value:
                        next_row += 1
                    existing_text = sheet_cci.cell(row=next_row, column=1).value if sheet_cci.cell(
                        row=next_row,
                        column=1).value else ""
                    new_text = existing_text + ("\n" if existing_text.strip() else "") + ci_number.strip()
                    sheet_cci.cell(row=next_row, column=1).value = new_text

                # Save the workbook
                workbook_cci.save(file_path_cci)
            total_quantity = 0
            total_carton = 0
            try:
                if format_value == 'PVH':
                    sheet_ctpat = workbook_ctpat['TOMMY format']
                    for cell in ['A9', 'B9', 'C9', 'D9', 'E31', 'E29', 'E33', 'B2', 'E43', 'D51', 'D9']:
                        sheet_ctpat[cell].alignment = Alignment(horizontal='center', vertical='top', wrap_text=True)
                    if not sheet_ctpat['E31'].value:
                        sheet_ctpat['E31'] = forwarder_value
                    if not sheet_ctpat['E33'].value:
                        sheet_ctpat['E33'] = name_value
                    if not sheet_ctpat['E29'].value:
                        sheet_ctpat['E29'] = formatted_etd_date
                        # picture1
                    if not sheet_ctpat['B2'].value:
                        img = Image('D:/PVH-USA/Picture1.png')
                        sheet_ctpat.add_image(img, 'B2')
                        img.anchor = 'B2'
                        # picture5
                    if not sheet_ctpat['E43'].value:
                        img = Image('D:/PVH-USA/Picture5.png')
                        sheet_ctpat.add_image(img, 'E43')
                        img.anchor = 'E43'
                        # picture6
                    if not sheet_ctpat['D51'].value:
                        img = Image('D:/PVH-USA/Picture6.png')
                        sheet_ctpat.add_image(img, 'D51')
                        img.anchor = 'D51'
                        # Calculate sum of quantities from C10 to C15
                        # total_quantity = 0
                        # total_carton = 0
                        for text in unique_texts:
                            quantity = int(text[0])
                            carton_val = int(text[3])
                            total_quantity += quantity
                            total_carton += carton_val
                        # Retrieve the existing value in cell C21 (if any) and add it to the total
                        existing_value = sheet_ctpat['C21'].value or 0
                        total_quantity += existing_value
                        existing_value = sheet_ctpat['D21'].value or 0
                        total_carton += existing_value
                        # Put the total in cell C21
                        sheet_ctpat['C21'] = total_quantity
                        sheet_ctpat['D21'] = total_carton
                        # Debugging: print the total quantity to verify
                        print("Total Quantity:", total_quantity)
                        print("Total Carton:", total_carton)
                    # Iterate over unique_texts and update sheet_cci
                    for text in unique_texts:
                        print("Text from td:", text)
                        # po_no
                        next_row_po = 9
                        while sheet_ctpat.cell(row=next_row_po, column=1).value:
                            next_row_po += 1
                        existing_text_po = sheet_ctpat.cell(row=next_row_po, column=1).value if sheet_ctpat.cell(
                            row=next_row_po,
                            column=1).value else ""
                        new_text_po = existing_text_po + ("\n" if existing_text_po.strip() else "") + text[1].strip()
                        sheet_ctpat.cell(row=next_row_po, column=1).value = new_text_po
                        # style
                        next_row_style = 9
                        while sheet_ctpat.cell(row=next_row_style, column=2).value:
                            next_row_style += 1
                        existing_text_style = sheet_ctpat.cell(row=next_row_style, column=2).value if sheet_ctpat.cell(
                            row=next_row_style,
                            column=2).value else ""
                        new_text_style = existing_text_style + ("\n" if existing_text_style.strip() else "") + text[
                            2].strip()
                        sheet_ctpat.cell(row=next_row_style, column=2).value = new_text_style
                        # qty
                        next_row_qty = 9
                        while sheet_ctpat.cell(row=next_row_qty, column=3).value:
                            next_row_qty += 1
                        existing_text_qty = sheet_ctpat.cell(row=next_row_qty, column=3).value if sheet_ctpat.cell(
                            row=next_row_qty,
                            column=3).value else ""
                        new_text_qty = existing_text_qty + ("\n" if existing_text_qty.strip() else "") + text[0].strip()
                        sheet_ctpat.cell(row=next_row_qty, column=3).value = new_text_qty
                        # carton_value
                        next_row = 9
                        while sheet_ctpat.cell(row=next_row, column=4).value:
                            next_row += 1
                        existing_text = sheet_ctpat.cell(row=next_row, column=4).value if sheet_ctpat.cell(row=next_row,
                                                                                                           column=4).value else ""
                        new_text = existing_text + ("\n" if existing_text.strip() else "") + text[3].strip()
                        sheet_ctpat.cell(row=next_row, column=4).value = new_text
                    workbook_ctpat.save(file_path_ctpat)
                elif format_value == 'CKJ':
                    # CKJ
                    sheet_ckj = workbook_ckj['CKJ FORMAT']
                    for cell in ['A10', 'B10', 'C10', 'D10', 'E26', 'E24', 'E28', 'D10']:
                        sheet_ckj[cell].alignment = Alignment(horizontal='center', vertical='top', wrap_text=True)
                    if not sheet_ckj['E26'].value:
                        sheet_ckj['E26'] = forwarder_value
                    if not sheet_ckj['E28'].value:
                        sheet_ckj['E28'] = name_value
                    if not sheet_ckj['E24'].value:
                        sheet_ckj['E24'] = formatted_etd_date
                        # picture5
                    if not sheet_ckj['E38'].value:
                        img = Image('D:/PVH-USA/Picture5.png')
                        sheet_ckj.add_image(img, 'E38')
                        img.anchor = 'E38'
                    #     picture6
                    if not sheet_ckj['D46'].value:
                        img = Image('D:/PVH-USA/Picture6.png')
                        sheet_ckj.add_image(img, 'D46')
                        img.anchor = 'D46'
                    # Calculate sum of quantities from C10 to C15
                    # total_quantity = 0
                    # total_carton = 0
                    for text in unique_texts:
                        quantity = int(text[0])
                        carton_val = int(text[3])
                        total_quantity += quantity
                        total_carton += carton_val
                    # Retrieve the existing value in cell C20 (if any) and add it to the total
                    existing_value = sheet_ckj['C20'].value or 0
                    total_quantity += existing_value
                    existing_value = sheet_ckj['D20'].value or 0
                    total_carton += existing_value
                    # Put the total in cell C20
                    sheet_ckj['C20'] = total_quantity
                    sheet_ckj['D20'] = total_carton
                    # Debugging: print the total quantity to verify
                    print("Total Quantity:", total_quantity)
                    print("Total Carton:", total_carton)
                    for text in unique_texts:
                        print("Text from td (PVH):", text)
                        # po_no
                        next_row = 10
                        while sheet_ckj.cell(row=next_row, column=1).value:
                            next_row += 1
                        existing_text = sheet_ckj.cell(row=next_row, column=1).value if sheet_ckj.cell(row=next_row,
                                                                                                       column=1).value else ""
                        new_text = existing_text + ("\n" if existing_text.strip() else "") + text[1].strip()
                        sheet_ckj.cell(row=next_row, column=1).value = new_text
                        # style
                        next_row = 10
                        while sheet_ckj.cell(row=next_row, column=2).value:
                            next_row += 1
                        existing_text = sheet_ckj.cell(row=next_row, column=2).value if sheet_ckj.cell(row=next_row,
                                                                                                       column=2).value else ""
                        new_text = existing_text + ("\n" if existing_text.strip() else "") + text[2].strip()
                        sheet_ckj.cell(row=next_row, column=2).value = new_text
                        # qty
                        next_row = 10
                        while sheet_ckj.cell(row=next_row, column=3).value:
                            next_row += 1
                        existing_text = sheet_ckj.cell(row=next_row, column=3).value if sheet_ckj.cell(row=next_row,
                                                                                                       column=3).value else ""
                        new_text = existing_text + ("\n" if existing_text.strip() else "") + text[0].strip()
                        sheet_ckj.cell(row=next_row, column=3).value = new_text
                        # carton_value
                        next_row = 10
                        while sheet_ckj.cell(row=next_row, column=4).value:
                            next_row += 1
                        existing_text = sheet_ckj.cell(row=next_row, column=4).value if sheet_ckj.cell(row=next_row,
                                                                                                       column=4).value else ""
                        new_text = existing_text + ("\n" if existing_text.strip() else "") + text[3].strip()
                        sheet_ckj.cell(row=next_row, column=4).value = new_text
                    workbook_ckj.save(file_path_ckj)
                    # return total_quantity, total_carton
            except Exception as e:
                print("Error:", e)
            # return n_wt_value, g_wt_value, total_quantity, total_carton, crm_fob_value
            return total_carton, g_wt_value, n_wt_value, total_quantity, crm_fob_value
        except Exception as e:
            print("Error:", e)
        # crm_qty_value,
    except Exception as e:
        print("Error:", e)
    finally:
     driver.quit()


def get_sort_key(filename):
    # Define priorities for each suffix
    priority_mapping = [
        ('-INV', 1),
        ('- CCI(USA)', 2),
        ('- CCI', 2),
        ('-PL', 3),
        ('- PVH(USA)', 4),
        ('- PVH', 4),
        ('- CKJ(USA)', 4),
        ('- CKJ', 4)
    ]
    # Set a default high value in case no match is found
    default_priority = 5
    # Check for each suffix in the filename
    for suffix, priority in priority_mapping:
        # Use string endswith to check for suffixes more accurately
        if filename.strip().endswith(suffix + '.pdf'):
            print(f"File: {filename} - Matched Suffix: {suffix} - Priority: {priority}")
            return priority, filename

    print(f"File: {filename} - No Matching Suffix - Default Priority: {default_priority}")
    return default_priority, filename

# Function to compare values (ignoring decimals)
# def compare_values(gtn_value, crm_value):
#     return "✔️" if int(float(gtn_value)) == int(float(crm_value)) else "❌"


# Function to merge PDFs
def merge_pdfs(pdf_list, output_path):
    pdf_writer = PdfWriter()
    for pdf in pdf_list:
        pdf_reader = PdfReader(pdf)
        for page_num in range(len(pdf_reader.pages)):
            pdf_writer.add_page(pdf_reader.pages[page_num])
    with open(output_path, 'wb') as out:
        pdf_writer.write(out)


# Choose the file using file dialog
filetypes = (('excel files', '*.xls'), ('excel files', '*.xlsx'), ('excel files', '*.ods'))
filename = filedialog.askopenfilename(
    title='Open excel',
    initialdir="/",
    filetypes=filetypes
)

# Read the data from the chosen file
df = pd.read_excel(filename)
ci_number_a = df['CI number'].tolist()
format_value_a = df['Category'].tolist()
booking_number_a = df['Booking Number'].tolist()
country_value_a = df['Country'].tolist()


def test_entry_bot():
    try:
        user = entry.get()
        passw = entry1.get()

        status_label = tk.Label(app, text="")
        status_label.grid(row=4, column=0, columnspan=4)
        app.update()
        opdict = {}
        current_booking_number = None
        current_format = None
        current_country = None
        file_path_ctpat = None
        file_path_ckj = None

        for i in range(len(ci_number_a)):
            ci_number = ci_number_a[i]
            booking_number = booking_number_a[i]
            format_value = format_value_a[i]
            country_value = country_value_a[i]

            if pd.notna(ci_number):
                if math.isnan(booking_number):  # Check for nan values
                    booking_number = current_booking_number
                else:
                    current_booking_number = booking_number
                    current_format = format_value
                    current_country = country_value
                if booking_number not in opdict:
                    opdict[booking_number] = {'CI_numbers': [ci_number], 'Category': current_format, 'Country': current_country}
                else:
                    opdict[booking_number]['CI_numbers'].append(ci_number)

        print(opdict)
        # Initialize Excel application
        excel = win32.Dispatch('Excel.Application')
        excel.Visible = False  # Set to True if you want Excel to be visible during execution

        for booking_number, data in opdict.items():
            ci_numbers = data['CI_numbers']
            format_value = data['Category']
            country_value = data['Country']
            # Delete files in the destination folder before processing the new booking number
            for root, dirs, files in os.walk('D:/Destination'):
                for file in files:
                    file_path = os.path.join(root, file)
                    os.remove(file_path)
                    time.sleep(5)
            # Open the 'CCI-NEW FORMAT (std.xlsx)' workbook
            file_name_cci = 'D:/PVH-USA/CCI-NEW FORMAT (std.xlsx).xlsx'
            destination_cci = 'D:/Destination'

            if os.path.exists(file_name_cci):
                shutil.copy(file_name_cci, destination_cci)
                time.sleep(3)
                file_path_cci = os.path.join(destination_cci, os.path.basename(file_name_cci))
                print("Source file copied successfully.")
                print("File path:", file_path_cci)

                if os.path.exists(file_path_cci):
                    print("Copied file exists:", file_path_cci)
                    workbook_cci = openpyxl.load_workbook(file_path_cci)
                    print("Worksheet names:", workbook_cci.sheetnames)

                    if format_value == 'PVH':
                        # Open the 'CTPAT FORMAT EXCEL - DIVE - PVH-KNIT.xlsx' workbook
                        source_file_ctpat = 'D:/PVH-USA/CTPAT FORMAT EXCEL - DIVE - PVH-KNIT.xlsx'
                        destination_ctpat = 'D:/Destination'

                        if os.path.exists(source_file_ctpat):
                            try:
                                shutil.copy(source_file_ctpat, destination_ctpat)
                                time.sleep(3)
                                file_path_ctpat = os.path.join(destination_ctpat, os.path.basename(source_file_ctpat))
                                print("Source file copied successfully.")
                                print("File path:", file_path_ctpat)

                                if os.path.exists(file_path_ctpat):
                                    print("Copied file exists:", file_path_ctpat)
                                    workbook_ctpat = openpyxl.load_workbook(file_path_ctpat)
                                    print("Worksheet names:", workbook_ctpat.sheetnames)
                                    workbook_ckj = openpyxl.Workbook()
                                    booking_number_int = int(booking_number)
                                    booking_number_str = str(booking_number_int)
                                    if len(booking_number_str) == 11:
                                        booking_number_str += '0'
                                    status_label.config(text=f"Processing Booking Number {booking_number_str}🔄")
                                    app.update()
                                    # gtn(booking_number, workbook_cci, workbook_ctpat, workbook_ckj, format_value, country_value)
                                    # Call gtn() and store the returned values
                                    invoice_date, invoice_number, inv_desc, hsn_code = scrape_invoice_number(ci_numbers[0], user, passw)
                                    result = gtn(booking_number, workbook_cci, workbook_ctpat, workbook_ckj, format_value, country_value, ci_numbers, invoice_date, invoice_number, inv_desc, hsn_code)
                                    # Ensure that gtn() returned valid values
                                    if result:
                                        # Unpack and remove commas
                                        item_qty, pkg_count, volume, total_amount, net_weight, gross_weight = result
                                        time.sleep(2)
                                        # Default values to prevent 'referenced before assignment' error
                                        total_carton = g_wt_value = n_wt_value = total_quantity = crm_fob_value = 0
                                        status_label.config(text=f"🎉 GTNran Sucessfully {booking_number_str}!")
                                        app.update()
                                        for ci_number in ci_numbers:
                                            scraping_result = scraping(
                                                user, passw, ci_number, workbook_cci, workbook_ctpat, workbook_ckj,
                                                file_path_ckj, file_path_cci, format_value, file_path_ctpat, booking_number
                                            )
                                            # Ensure scraping() returned values correctly
                                            if scraping_result and len(scraping_result):
                                                total_carton, g_wt, n_wt, total_quantity, fob_value = scraping_result
                                                # Print value and type of each variable for debugging
                                                print(
                                                    f"DEBUG: carton={total_carton} (type: {type(total_carton)}), g_wt={g_wt} (type: {type(g_wt)}), "
                                                    f"n_wt={n_wt} (type: {type(n_wt)}), quantity={total_quantity} (type: {type(total_quantity)}), "
                                                    f"fob_value={fob_value} (type: {type(fob_value)})")
                                                # Accumulate values instead of overwriting
                                                g_wt_value += float(g_wt.replace(",", ""))
                                                n_wt_value += float(n_wt.replace(",", ""))
                                                crm_fob_value += float(fob_value.replace(",", ""))
                                                # total_carton = total_carton  # or float(carton) if it can be a decimal
                                                # g_wt_value += float(g_wt)
                                                # n_wt_value += float(n_wt)
                                                # total_quantity = total_quantity
                                                # crm_fob_value += float(fob_value)
                                                status_label.config(text=f"🎉 Spandan ran successfully! CI Number: {ci_number}")
                                                app.update()

                                            else:
                                                print(
                                                    f"Warning: scraping() did not return expected values for CI {ci_number}")
                                                data = {
                                                    "Booking Number": booking_number,
                                                    "Error": f"Error while downloading running Spandan",
                                                    "Date/Time": datetime.now(),
                                                }
                                                add_data(data)
                                                continue
                                        renamed_folder = 'D:/Renamed-xlsx/'
                                        renamed_pdf_folder = 'D:/Renamed-PDF/'
                                        # Iterate over all files in the Destination folder (D:/Destination)
                                        for root, dirs, files in os.walk('D:/Destination'):
                                            for file in files:
                                                file_path = os.path.join(root, file)
                                                booking_number_int = int(booking_number)
                                                booking_number_str = str(booking_number_int)
                                                if len(booking_number_str) == 11:
                                                    booking_number_str += '0'
                                                format_part = file.split("-")[-2].strip().split(".")[0].replace('.xlsx', '')
                                                # first ci_number
                                                ci_number_first = ci_numbers[0]
                                                # Modify file naming based on country_value
                                                if country_value == 'USA':
                                                    new_file_name = f"{booking_number_str} - {ci_number_first} - {format_part}(USA).xlsx"
                                                    pdf_file_name = f"{booking_number_str} - {ci_number_first} - {format_part}(USA).pdf"
                                                else:
                                                    new_file_name = f"{booking_number_str} - {ci_number_first} - {format_part}.xlsx"
                                                    pdf_file_name = f"{booking_number_str} - {ci_number_first} - {format_part}.pdf"
                                                new_file_path = os.path.join(renamed_folder, new_file_name)
                                                shutil.copy(file_path, new_file_path)

                                                # Convert copied and renamed Excel files to PDF
                                                pdf_file_path = os.path.join(renamed_pdf_folder, pdf_file_name)
                                                # Use win32com for Excel to PDF conversion
                                                excel = win32.Dispatch("Excel.Application")
                                                wb = excel.Workbooks.Open(file_path)
                                                wb.ActiveSheet.ExportAsFixedFormat(0, pdf_file_path)
                                                wb.Close(SaveChanges=False)
                                                excel.Quit()
                                                # Move PDF file and remove Excel file
                                                new_pdf_file_path = os.path.join(renamed_pdf_folder, pdf_file_name)
                                                shutil.move(pdf_file_path, new_pdf_file_path.replace('.xlsx', '.pdf'))
                                                os.remove(file_path)

                                            print("Excel files converted to PDF and Excel files deleted successfully.")
                                        time.sleep(2)
                                        # Merge PDFs
                                        booking_dict = {}
                                        for file_name in os.listdir(renamed_pdf_folder):
                                            if file_name.endswith('.pdf'):
                                                booking_number = file_name.split('-')[0].strip()
                                                file_path = os.path.join(renamed_pdf_folder, file_name)

                                                if booking_number not in booking_dict:
                                                    booking_dict[booking_number] = []
                                                booking_dict[booking_number].append(file_path)

                                        for booking_number, pdf_files in booking_dict.items():
                                            if country_value == 'USA':
                                                # Exclude files with -CCI(USA) if country_value is USA
                                                filtered_files = [file for file in pdf_files if
                                                                  '- CCI(USA)' not in file]
                                                print("Filtered files (excluding - CCI(USA)):")
                                                for file in filtered_files:
                                                    print(file)
                                            else:
                                                # No filtering needed for other countries
                                                filtered_files = pdf_files
                                                # Sort files based on priority
                                            filtered_files.sort(key=get_sort_key)
                                            # Print the sorted file list for debugging
                                            print("Sorted PDF files order:")
                                            for pdf_file in filtered_files:
                                                print(pdf_file)
                                            # Define the path for the merged PDF
                                            ci_number_first = ci_numbers[0]
                                            merged_pdf_path = os.path.join(renamed_pdf_folder, f'{booking_number}-{ci_number_first}-DOC.pdf')
                                            # Ensure that filtered_files is used for merging
                                            if filtered_files:  # Ensure there are files to merge
                                                merge_pdfs(filtered_files, merged_pdf_path)
                                                print(f'Merged PDF created: {merged_pdf_path}')
                                        time.sleep(2)
                                        # Create a folder with the booking number and move all related files into it
                                        try:
                                            # Create a folder with the name of the booking number
                                            booking_folder = os.path.join(renamed_pdf_folder, booking_number_str)
                                            os.makedirs(booking_folder, exist_ok=True)
                                            # Move all files related to the booking number into the folder
                                            for file_name in os.listdir(renamed_pdf_folder):
                                                file_path = os.path.join(renamed_pdf_folder, file_name)
                                                # Check if it's a file (not a directory) and contains the booking number
                                                if os.path.isfile(file_path) and booking_number_str in file_name:
                                                    new_file_path = os.path.join(booking_folder, file_name)
                                                    shutil.move(file_path, new_file_path)
                                            print(
                                                f"All files for booking number {booking_number_str} have been moved to folder: {booking_folder}")
                                            # Ensure values are assigned
                                            total_carton = total_carton or 0
                                            g_wt_value = g_wt_value or 0.0
                                            n_wt_value = n_wt_value or 0.0
                                            total_quantity = total_quantity or 0
                                            crm_fob_value = crm_fob_value or 0.0
                                            print(
                                                f"crm_QTY: {total_quantity}, crm_CTNS: {total_carton}, crm_GROSS.WT: {g_wt_value}, crm_NET.WT: {n_wt_value}, crm_FOB VALUE: {crm_fob_value}")
                                            # GTN & CRM Values
                                            gtn_QTY, gtn_CTNS, gtn_CBM, gtn_GROSS_WT, gtn_NET_WT, gtn_FOB_VALUE = item_qty, pkg_count, volume, gross_weight, net_weight, total_amount
                                            crm_QTY, crm_CTNS, crm_GROSS_WT, crm_NET_WT, crm_FOB_VALUE = total_quantity, total_carton, g_wt_value, n_wt_value, crm_fob_value

                                            # Function to compare values (ignoring decimals)
                                            def compare_values(gtn_value, crm_value):
                                                return "✓" if int(float(gtn_value)) == int(float(crm_value)) else "❌"
                                            # Comparison results
                                            comparison_results = {
                                                "QTY (True/False)": compare_values(gtn_QTY, crm_QTY),
                                                "CTNS (True/False)": compare_values(gtn_CTNS, crm_CTNS),
                                                "GROSS.WT (True/False)": compare_values(gtn_GROSS_WT, crm_GROSS_WT),
                                                "NET.WT (True/False)": compare_values(gtn_NET_WT, crm_NET_WT),
                                                "FOB VALUE (True/False)": compare_values(gtn_FOB_VALUE, crm_FOB_VALUE),
                                            }
                                            data = {
                                                "Booking Number": booking_number_str,
                                                "gtn_QTY": item_qty, "gtn_CTNS": pkg_count, "gtn_CBM": volume,
                                                "gtn_GROSS.WT": gross_weight, "gtn_NET.WT": net_weight,
                                                "gtn_FOB VALUE": total_amount,
                                                "crm_QTY": total_quantity, "crm_CTNS": total_carton,
                                                "crm_GROSS.WT": g_wt_value,
                                                "crm_NET.WT": n_wt_value, "crm_FOB VALUE": crm_fob_value,
                                                **comparison_results,
                                                "Status": "Completed",
                                                "Date/Time": datetime.now(),
                                            }
                                            add_data(data)
                                            status_label.config(text=f"🎉 Finally, data updated to Google Sheet! Booking No.: {booking_number_str}")
                                            app.update()
                                        except Exception as e:
                                            print("Error while creating the booking folder or moving files:", e)
                                    else:
                                        print("gtn() did not return True or a valid condition.")
                            except Exception as e:
                                print("Error:", e)
                                data = {
                                    "Booking Number": booking_number,
                                    "Error": f"Error",
                                    "Date/Time": datetime.now(),
                                }
                                add_data(data)

                    elif format_value == 'CKJ':
                        # Open the 'CTPAT FORMAT EXCEL - DIV - CKJ-KNIT' workbook
                        source_file_ckj = 'D:/PVH-USA/CTPAT FORMAT EXCEL - DIV - CKJ-KNIT.xlsx'
                        destination_ckj = 'D:/Destination'

                        if os.path.exists(source_file_ckj):
                            try:
                                shutil.copy(source_file_ckj, destination_ckj)
                                time.sleep(3)
                                file_path_ckj = os.path.join(destination_ckj, os.path.basename(source_file_ckj))
                                print("Source file copied successfully.")
                                print("File path:", file_path_ckj)

                                if os.path.exists(file_path_ckj):
                                    print("Copied file exists:", file_path_ckj)
                                    workbook_ckj = openpyxl.load_workbook(file_path_ckj)
                                    print("Worksheet names:", workbook_ckj.sheetnames)
                                    workbook_ctpat = openpyxl.Workbook()
                                    booking_number_int = int(booking_number)
                                    booking_number_str = str(booking_number_int)
                                    if len(booking_number_str) == 11:
                                        booking_number_str += '0'
                                    status_label.config(text=f"Processing Booking Number {booking_number_str}...")
                                    app.update()

                                    # gtn(booking_number, workbook_cci, workbook_ctpat, workbook_ckj, format_value, country_value)
                                    # Call gtn() and store the returned values
                                    invoice_date, invoice_number, inv_desc, hsn_code = scrape_invoice_number(ci_numbers[0], user, passw)
                                    result = gtn(booking_number, workbook_cci, workbook_ctpat, workbook_ckj,
                                                 format_value, country_value, ci_numbers, invoice_date, invoice_number, inv_desc, hsn_code)

                                    # Ensure that gtn() returned valid values
                                    if result:
                                        item_qty, pkg_count, volume, total_amount, net_weight, gross_weight = result  # Unpacking values
                                        time.sleep(2)
                                        # Default values to prevent 'referenced before assignment' error
                                        total_carton = g_wt_value = n_wt_value = total_quantity = crm_fob_value = 0
                                        status_label.config(text=f"🎉 GTN ran successfully! Booking No.: {booking_number_str}")
                                        app.update()
                                        for ci_number in ci_numbers:
                                            scraping_result = scraping(
                                                user, passw, ci_number, workbook_cci, workbook_ctpat, workbook_ckj,
                                                file_path_ckj, file_path_cci, format_value, file_path_ctpat, booking_number
                                            )
                                            # Ensure scraping() returned values correctly
                                            if scraping_result and len(scraping_result):
                                                total_carton, g_wt, n_wt, total_quantity, fob_value = scraping_result
                                                # Print value and type of each variable for debugging
                                                print(
                                                    f"DEBUG: carton={total_carton} (type: {type(total_carton)}), g_wt={g_wt} (type: {type(g_wt)}), "
                                                    f"n_wt={n_wt} (type: {type(n_wt)}), quantity={total_quantity} (type: {type(total_quantity)}), "
                                                    f"fob_value={fob_value} (type: {type(fob_value)})")
                                                # Accumulate values instead of overwriting
                                                # total_carton += float(carton)  # or float(carton) if it can be a decimal
                                                g_wt_value += float(g_wt.replace(",", ""))
                                                n_wt_value += float(n_wt.replace(",", ""))
                                                crm_fob_value += float(fob_value.replace(",", ""))
                                                # g_wt_value += float(g_wt)
                                                # n_wt_value += float(n_wt)
                                                # total_quantity += float(quantity)
                                                # crm_fob_value += float(fob_value)
                                                status_label.config(text=f"🎉 Spandan ran successfully! CI Number: {ci_number}")
                                                app.update()
                                            else:
                                                print(
                                                    f"Warning: scraping() did not return expected values for CI {ci_number}")
                                                data = {
                                                    "Booking Number": booking_number,
                                                    "Error": f"Error while downloading running Spandan",
                                                    "Date/Time": datetime.now(),
                                                }
                                                add_data(data)
                                                continue
                                        renamed_folder = 'D:/Renamed-xlsx/'
                                        renamed_pdf_folder = 'D:/Renamed-PDF/'
                                        # Iterate over all files in the Destination folder (D:/Destination)
                                        for root, dirs, files in os.walk('D:/Destination'):
                                            for file in files:
                                                file_path = os.path.join(root, file)
                                                booking_number_int = int(booking_number)
                                                booking_number_str = str(booking_number_int)
                                                if len(booking_number_str) == 11:
                                                    booking_number_str += '0'
                                                format_part = file.split("-")[-2].strip().split(".")[0].replace('.xlsx', '')
                                                # first ci_number
                                                ci_number_first = ci_numbers[0]
                                                # Modify file naming based on country_value
                                                if country_value == 'USA':
                                                    new_file_name = f"{booking_number_str} - {ci_number_first} - {format_part}(USA).xlsx"
                                                    pdf_file_name = f"{booking_number_str} - {ci_number_first} - {format_part}(USA).pdf"
                                                else:
                                                    new_file_name = f"{booking_number_str} - {ci_number_first} - {format_part}.xlsx"
                                                    pdf_file_name = f"{booking_number_str} - {ci_number_first} - {format_part}.pdf"
                                                new_file_path = os.path.join(renamed_folder, new_file_name)
                                                shutil.copy(file_path, new_file_path)

                                                # Convert copied and renamed Excel files to PDF
                                                pdf_file_path = os.path.join(renamed_pdf_folder, pdf_file_name)
                                                # Use win32com for Excel to PDF conversion
                                                excel = win32.Dispatch("Excel.Application")
                                                wb = excel.Workbooks.Open(file_path)
                                                wb.ActiveSheet.ExportAsFixedFormat(0, pdf_file_path)
                                                wb.Close(SaveChanges=False)
                                                excel.Quit()
                                                # Move PDF file and remove Excel file
                                                new_pdf_file_path = os.path.join(renamed_pdf_folder, pdf_file_name)
                                                shutil.move(pdf_file_path, new_pdf_file_path.replace('.xlsx', '.pdf'))
                                                os.remove(file_path)
                                            print("Excel files converted to PDF and Excel files deleted successfully.")
                                        time.sleep(2)
                                        # Merge PDFs
                                        booking_dict = {}
                                        for file_name in os.listdir(renamed_pdf_folder):
                                            if file_name.endswith('.pdf'):
                                                booking_number = file_name.split('-')[0].strip()
                                                file_path = os.path.join(renamed_pdf_folder, file_name)

                                                if booking_number not in booking_dict:
                                                    booking_dict[booking_number] = []
                                                booking_dict[booking_number].append(file_path)
                                        for booking_number, pdf_files in booking_dict.items():
                                            if country_value == 'USA':
                                                # Exclude files with -CCI(USA) if country_value is USA
                                                filtered_files = [file for file in pdf_files if
                                                                  '- CCI(USA)' not in file]
                                                print("Filtered files (excluding - CCI(USA)):")
                                                for file in filtered_files:
                                                    print(file)
                                            else:
                                                # No filtering needed for other countries
                                                filtered_files = pdf_files
                                                # Sort files based on priority
                                            filtered_files.sort(key=get_sort_key)
                                            # Print the sorted file list for debugging
                                            print("Sorted PDF files order:")
                                            for pdf_file in filtered_files:
                                                print(pdf_file)
                                            # Define the path for the merged PDF
                                            ci_number_first = ci_numbers[0]
                                            merged_pdf_path = os.path.join(renamed_pdf_folder, f'{booking_number}-{ci_number_first}-DOC.pdf')
                                            # Ensure that filtered_files is used for merging
                                            if filtered_files:  # Ensure there are files to merge
                                                merge_pdfs(filtered_files, merged_pdf_path)
                                                print(f'Merged PDF created: {merged_pdf_path}')
                                            time.sleep(2)
                                            # # first ci_number
                                            # ci_number_first = ci_numbers[0]
                                            # merged_pdf_path = os.path.join(renamed_pdf_folder, f'{booking_number}-{ci_number_first}-DOC.pdf')
                                            # merge_pdfs(pdf_files, merged_pdf_path)
                                            # print(f'Merged PDF created: {merged_pdf_path}')
                                        time.sleep(2)
                                        # Create a folder with the booking number and move all related files into it
                                        try:
                                            # Create a folder with the name of the booking number
                                            booking_folder = os.path.join(renamed_pdf_folder, booking_number_str)
                                            os.makedirs(booking_folder, exist_ok=True)

                                            # Move all files related to the booking number into the folder
                                            for file_name in os.listdir(renamed_pdf_folder):
                                                file_path = os.path.join(renamed_pdf_folder, file_name)

                                                # Check if it's a file (not a directory) and contains the booking number
                                                if os.path.isfile(file_path) and booking_number_str in file_name:
                                                    new_file_path = os.path.join(booking_folder, file_name)
                                                    shutil.move(file_path, new_file_path)
                                            print(
                                                f"All files for booking number {booking_number_str} have been moved to folder: {booking_folder}")
                                            # Ensure values are assigned
                                            total_carton = total_carton or 0
                                            g_wt_value = g_wt_value or 0.0
                                            n_wt_value = n_wt_value or 0.0
                                            total_quantity = total_quantity or 0
                                            crm_fob_value = crm_fob_value or 0.0
                                            print(
                                                f"crm_QTY: {total_quantity}, crm_CTNS: {total_carton}, crm_GROSS.WT: {g_wt_value}, crm_NET.WT: {n_wt_value}, crm_FOB VALUE: {crm_fob_value}")
                                            # GTN & CRM Values
                                            gtn_QTY, gtn_CTNS, gtn_CBM, gtn_GROSS_WT, gtn_NET_WT, gtn_FOB_VALUE = item_qty, pkg_count, volume, gross_weight, net_weight, total_amount
                                            crm_QTY, crm_CTNS, crm_GROSS_WT, crm_NET_WT, crm_FOB_VALUE = total_quantity, total_carton, g_wt_value, n_wt_value, crm_fob_value

                                            # Function to compare values (ignoring decimals)
                                            def compare_values(gtn_value, crm_value):
                                                return "✓" if int(float(gtn_value)) == int(float(crm_value)) else "❌"

                                            # Comparison results
                                            comparison_results = {
                                                "QTY (True/False)": compare_values(gtn_QTY, crm_QTY),
                                                "CTNS (True/False)": compare_values(gtn_CTNS, crm_CTNS),
                                                "GROSS.WT (True/False)": compare_values(gtn_GROSS_WT, crm_GROSS_WT),
                                                "NET.WT (True/False)": compare_values(gtn_NET_WT, crm_NET_WT),
                                                "FOB VALUE (True/False)": compare_values(gtn_FOB_VALUE, crm_FOB_VALUE),
                                            }

                                            data = {
                                                "Booking Number": booking_number_str,
                                                "gtn_QTY": item_qty, "gtn_CTNS": pkg_count, "gtn_CBM": volume,
                                                "gtn_GROSS.WT": gross_weight, "gtn_NET.WT": net_weight,
                                                "gtn_FOB VALUE": total_amount,
                                                "crm_QTY": total_quantity, "crm_CTNS": total_carton,
                                                "crm_GROSS.WT": g_wt_value,
                                                "crm_NET.WT": n_wt_value, "crm_FOB VALUE": crm_fob_value,
                                                **comparison_results,
                                                "Status": "Completed",
                                                "Date/Time": datetime.now(),
                                            }

                                            add_data(data)
                                            status_label.config(text=f"🎉 Finally Data updated to Google sheet! Booking no.:{booking_number_str}")
                                            app.update()
                                            # data = {
                                            #     "Booking Number": booking_number_str,
                                            #     "gtn_QTY": item_qty,  # Correct
                                            #     "gtn_CTNS": pkg_count,  # Correct
                                            #     "gtn_CBM": volume,  # Correct
                                            #     "gtn_GROSS.WT": gross_weight,  # Correct
                                            #     "gtn_NET.WT": net_weight,  # Correct
                                            #     "gtn_FOB VALUE": total_amount,  # Correct
                                            #     # CRM values (corrected mapping)
                                            #     "crm_QTY": total_quantity,  # Should be 4944
                                            #     "crm_CTNS": total_carton,  # Should be 412
                                            #     "crm_GROSS.WT": g_wt_value,  # Should be 1478.99
                                            #     "crm_NET.WT": n_wt_value,  # Should be 1112.4
                                            #     "crm_FOB VALUE": crm_fob_value,  # Should be 31246.08
                                            #
                                            #     "Status": "Completed",
                                            #     "Date/Time": datetime.now(),
                                            # }
                                            # add_data(data)
                                        except Exception as e:
                                            print("Error while creating the booking folder or moving files:", e)
                                    else:
                                        print("gtn() did not return True or a valid condition.")
                            except Exception as e:
                                print("Error:", e)
                                data = {
                                    "Booking Number": booking_number,
                                    "Error": f"Error",
                                    "Date/Time": datetime.now(),
                                }
                                add_data(data)
        app.destroy()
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

