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

from main import ci_number_a

# from webdriver_manager.chrome import ChromeDriverManager
os.system("taskkill /f /im excel.exe >nul 2>&1")
warnings.filterwarnings("ignore", message="wmf image format is not supported", category=UserWarning)


def scrape_invoice_number():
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
        username.send_keys("99901207")
        password = driver.find_element(By.ID, "password")
        password.send_keys("99901207")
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
            f"javascript:openAccessPage('http://f1pla-production02.shahi.co.in:8080/ShahiLogisticsDiv/shahiwebpages/MvxExp/PRE/division.action?appName=LGPRE' , 'Logistic Logistics Pre Shipment    -  (Division)' , '12828' , 'R' , '99901207', 'N', '50015135', 'N'); ")
        for i in driver.window_handles:
            if i not in handles:
                driver.switch_to.window(i)
                break
        time.sleep(5)
        ci_number = str("3725023499")  # Convert to string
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

        invoice_date = driver.find_element(By.CSS_SELECTOR, "#inv_date").get_attribute("value")
        print(invoice_date)
        return invoice_date
    except:
        print("Error")


def gtn(invoice_date):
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

        # booking_number_str = str(int(booking_number))
        # if len(booking_number_str) == 11:
        #     booking_number_str += '0'
        # input_field.send_keys(booking_number_str)
        # print(booking_number_str)
        booking_number = "515111865263"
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
                        inv_number = wait.until(ec.element_to_be_clickable((By.XPATH,
                                                                            "//a[contains(@href, 'PageResolver.jsp?pageResolverType=OrdersViewDocumentResolver')]")))
                        action_chains = ActionChains(driver)
                        action_chains.double_click(inv_number).perform()
                    except NoSuchElementException:
                        print("Element not found")
                    time.sleep(5)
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
                            bank_name.send_keys('ICICI BANK LTD.,')
                            vendor_invoice_number = driver.find_element(
                                By.XPATH,
                                "//input[@type='hidden' and @value='VendorInvoiceNumber']/following::input[contains(@name,'propertyValue')][1]"
                            )
                            vendor_invoice_number.send_keys('3725023499')  # pass ci_number_a
                            swift_number = driver.find_element(
                                By.XPATH,
                                "//input[@value='SwiftNo']/ancestor::tr/following-sibling::tr[1]/td[last()]//input"
                            )
                            swift_number.send_keys('ICICINBBCTS ,')  # pass ci_number_a
                            bank_address_3 = driver.find_element(
                                By.XPATH,
                                "//input[@value='BankAddress3']/ancestor::tr/following-sibling::tr[1]/td[1]//input"
                            )
                            bank_address_3.send_keys(
                                "SCO 104-105, SECTOR 16,\n"
                                "FARIDABAD-121002\n"
                                "IFSC CODE : ICIC0000083,\n"
                                "ACCOUNT NUMBER : 000706001289,"
                            )

                            statement_text = (
                                "Statement on Origin:\n"
                                "The exporter SHAHI EXPORTS PVT. LTD. "
                                "(REX# INREX0588085481TC019) of the products covered by this document "
                                "declares that, except where otherwise clearly indicated, these products "
                                "are of Indian preferential origin according to rules of origin of the "
                                "Generalised System of Preferences of the European Union and that the "
                                "origin criterion met is \"W\" and HS code is : (As per Spandan).\n\n"
                                "EORI: (NL805768713)\n"
                                "Description: (As per Spandan)\n"
                                "GST INV#: (As per Spandan)\n"
                                "DT: (As per Spandan Tax invoice date)"
                            )

                            textarea = driver.find_element(
                                By.XPATH,
                                "//textarea[contains(@name,'propertyValue')]"
                            )

                            textarea.clear()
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
                            packing_method = wait.until(ec.element_to_be_clickable((By.ID, "CommercialInvoice_packingMethod")))
                            Select(packing_method).select_by_value("CT")
                            time.sleep(8)
                            try:
                                parent_element = wait.until(ec.presence_of_element_located(
                                    (By.XPATH, '//td/a[contains(@href, "jumpToStep(\'Review\')")]')))
                                preview_terms_link = parent_element.find_element(By.XPATH, './span[contains(text(), "Preview")]')
                                driver.execute_script("arguments[0].scrollIntoView({block:'center'});",
                                                      preview_terms_link)
                                time.sleep(1)
                                driver.execute_script("arguments[0].click();", preview_terms_link)
                                preview_terms_link.click()
                                print("Clicked on 'Preview'.")
                            except NoSuchElementException:
                                print("Could not find 'Preview' link.")
                        except Exception as e:
                            print("Error during invoice creation:", e)
                            return False
                else:
                    try:
                        inv_number = wait.until(ec.element_to_be_clickable((By.XPATH,
                                                                            "//a[contains(@href, 'PageResolver.jsp?pageResolverType=OrdersViewDocumentResolver')]")))
                        action_chains = ActionChains(driver)
                        action_chains.double_click(inv_number).perform()
                    except NoSuchElementException:
                        print("Element not found")
                    time.sleep(5)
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
                            bank_name.send_keys('ICICI BANK LTD.,')
                            vendor_invoice_number = driver.find_element(
                                By.XPATH,
                                "//input[@type='hidden' and @value='VendorInvoiceNumber']/following::input[contains(@name,'propertyValue')][1]"
                            )
                            vendor_invoice_number.send_keys('3725023499')  # pass ci_number_a
                            swift_number = driver.find_element(
                                By.XPATH,
                                "//input[@value='SwiftNo']/ancestor::tr/following-sibling::tr[1]/td[last()]//input"
                            )
                            swift_number.send_keys('ICICINBBCTS ,')  # pass ci_number_a
                            bank_address_3 = driver.find_element(
                                By.XPATH,
                                "//input[@value='BankAddress3']/ancestor::tr/following-sibling::tr[1]/td[1]//input"
                            )
                            bank_address_3.send_keys(
                                "SCO 104-105, SECTOR 16,\n"
                                "FARIDABAD-121002\n"
                                "IFSC CODE : ICIC0000083,\n"
                                "ACCOUNT NUMBER : 000706001289,"
                            )

                            statement_text = (
                                "Statement on Origin:\n"
                                "The exporter SHAHI EXPORTS PVT. LTD. "
                                "(REX# INREX0588085481TC019) of the products covered by this document "
                                "declares that, except where otherwise clearly indicated, these products "
                                "are of Indian preferential origin according to rules of origin of the "
                                "Generalised System of Preferences of the European Union and that the "
                                "origin criterion met is \"W\" and HS code is : (As per Spandan).\n\n"
                                "EORI: (NL805768713)\n"
                                "Description: (As per Spandan)\n"
                                "GST INV#: (As per Spandan)\n"
                                "DT: (As per Spandan Tax invoice date)"
                            )

                            textarea = driver.find_element(
                                By.XPATH,
                                "//textarea[contains(@name,'propertyValue')]"
                            )

                            textarea.clear()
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
                            time.sleep(1)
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
                                        print("Checkboxes found clicking")
                                        if not checkbox.is_selected():
                                            driver.execute_script("arguments[0].click();", checkbox)
                                            print(f"Clicked checkbox for: {cell_text}")
                                except NoSuchElementException:
                                    print()
                                    continue
                            time.sleep(1)
                            packing_method = wait.until(
                                ec.element_to_be_clickable((By.ID, "CommercialInvoice_packingMethod"))
                            )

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
                        except Exception as e:
                            print("Error during invoice creation:", e)
                            return False
    except:
        print("error")


invoice_date = scrape_invoice_number()
gtn(invoice_date)
