import os
import builtins
import re
import json
import sys
from urllib.parse import urljoin

import datetime
import time

import pandas as pd
from openpyxl import Workbook, load_workbook
from controller_list import (
    CONTROLLER_COLUMNS,
    load_controller_list,
    load_saved_controller_path,
    load_saved_login_path,
    load_saved_page_links,
    load_saved_selections,
    find_unavailable_selections,
    save_page_links,
    save_selections,
    save_controller_path,
    save_login_path,
)
from login_workbook import load_login_users
from scan_results import record_scan_failure, retry_failed_controllers

import requests
from selenium import webdriver
from selenium.common.exceptions import WebDriverException
from selenium.common.exceptions import TimeoutException
from selenium.webdriver.support.select import Select
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.edge.service import Service

from bs4 import BeautifulSoup
from trend_html import find_value_cell
from page_catalog import extract_page_links, merge_page_links

import tkinter as tk
from tkinter import ttk
from tkinter import filedialog, messagebox
from tkinter import ttk


#____________________________________________
#Constants

SHEET_NAME = 'Trend_OS_full_list'
OUTPUT = 'scan_results_'+str(datetime.datetime.now()).split('.')[0].replace(' ','').replace(':','').replace('-','')+'.xlsx'
LOGIN_FILE = 'OS_logins.xlsx'
PARAMETER_TABLE_LIST = {'id':'parameterTable', 'name':'Adjust'}
LOADTIME = 1.8 #used for wait time before scanning/testing page
NAVIGATION_MAX_ATTEMPTS = 3
NAVIGATION_TIMEOUT = 15
NAVIGATION_RETRY_DELAY = 1
LOGFILE = "trend_web_bot.log"
ERRORLOG = "error.log"

EXCEL_MAPPING = {"siteLabel":'Site Name', "LanNo":'LAN', "NodeAddress":'OS', "nodeIpAddr":'IP Address'}

#______________________________________________

#portability functions
def resource_path(relative_path):
    import sys, os
    base_path = getattr(sys, '_MEIPASS', os.path.dirname(__file__))
    return os.path.join(base_path, relative_path)

def get_driver(options):
    service = Service(resource_path("msedgedriver.exe"))
    return webdriver.Edge(service=service, options=options)

def application_path(relative_path):
    if getattr(sys, 'frozen', False):
        base_path = os.path.dirname(sys.executable)
    else:
        base_path = os.path.dirname(__file__)
    return os.path.join(base_path, relative_path)

def choose_controller_list(parent):
    return filedialog.askopenfilename(
        parent=parent,
        title="Select controller list",
        filetypes=[
            ("CSV and Excel files", "*.csv *.xlsx *.xlsm"),
            ("CSV files", "*.csv"),
            ("Excel workbooks", "*.xlsx *.xlsm"),
        ],
    )


def choose_login_workbook(parent):
    return filedialog.askopenfilename(
        parent=parent,
        title="Select login workbook",
        filetypes=[
            ("Excel workbooks", "*.xlsx *.xlsm"),
            ("Excel workbook", "*.xlsx"),
            ("Macro-enabled workbook", "*.xlsm"),
        ],
    )


def controller_sites(data):
    site_values = data["siteLabel"].fillna("Unassigned").astype(str).str.strip()
    site_values = site_values.replace("", "Unassigned")
    return sorted(set(site_values))


def log_controller_list_details(sheet_name, detected_columns):
    log.login(f"controller list worksheet: {sheet_name}")
    log.login(f"detected controller columns: {detected_columns}")
    missing_columns = [
        EXCEL_MAPPING[field]
        for field in CONTROLLER_COLUMNS
        if field not in detected_columns
    ]
    if missing_columns:
        log.login(
            "controller list columns not found; corresponding values will be left blank: "
            f"{missing_columns}"
        )


def create_scan_workbook(controller_path, data):
    if os.path.splitext(controller_path)[1].lower() != ".csv":
        return load_workbook(controller_path)

    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Controller List"
    sheet.append(list(EXCEL_MAPPING.values()))
    for _, row in data.iterrows():
        item = controller(row)
        sheet.append([item.site, item.lan, item.os, item.ip])
    return workbook

#Relative file paths from constants for portability
ResultSheet = application_path(OUTPUT)
loginsFile = application_path(LOGIN_FILE)
LogFile = application_path(LOGFILE)
ErrorLog = application_path(ERRORLOG)

#functions

def find_origVal(soup, target_text):
    #used for editable fields
    log.login(f"find_origVal fct, looking for {target_text}")
    try:
        val = find_associated_element(soup, target_text)
        log.login(f"looking in {val}")
        origVal=val.find('input', attrs={"name":re.compile("origVal$")})['value']
        log.login(f"Found origVal : {origVal}")
        return origVal
    except Exception as e:
        log.login(f"Could not find origVal - {e}")

def write_newVal(html_content, target_text, value, driver):

    def write_newVal_editable(html_content, target_text, value, driver):
        #not to be used directly, implemented through write_newVal
        log.login(f"write_newVal_editable fct, looking for {target_text}")
        try:
            log.login(f"newVal id: {target_text}")
            newVal = driver.find_element(By.ID, target_text)
            log.login(f"newVal: {newVal}")
            newVal.click()
            newVal.clear()
            newVal.send_keys(value)
            return True
        except Exception as e:
            log.login(f"write_newVal_editable fct error: {e}")
            return False
        
    def write_newVal_ass(html_content, target_text, value, driver):
        #not to be used directly, implemented through write_newVal
        log.login(f"write_newVal_ass fct, looking for {target_text}")
        try:
            soup = BeautifulSoup(html_content, 'html.parser')
            val = find_associated_element(soup, target_text)
            log.login(f"looking in: {val}")
            newVal_el=val.find('input', attrs={"name":re.compile("newVal$")})
            log.login(f"Found newVal el: {newVal_el}")
            newVal_id = newVal_el['id']
            log.login(f"newVal id: {newVal_id}")
            newVal = driver.find_element("id", newVal_id)
            log.login(f"newVal: {newVal}")
            newVal.clear()
            newVal.send_keys(value)
            return True
        except Exception as e:
            log.login(f"write_newVal_ass fct error: {e}")
            return False
        
    log.login(f"write_newVal fct, looking for {target_text}")
    test = write_newVal_editable(html_content, target_text, value, driver)
    log.login(f"tried to find editable field. Success = {test}")
    if test == False:
        test = write_newVal_ass(html_content, target_text, value, driver)
        log.login(f"tried to find non-editable, associated field. Success = {test}")
    log.login(f"write_newVal fct completed. Success = {test}")
    return test
  
def select_newVal(html_content, target_text, value, driver):
    log.login(f"select_newVal fct, looking for {target_text}")
    try:
        soup = BeautifulSoup(html_content, 'html.parser')
        val = find_associated_element(soup, target_text)
        log.login(f"looking in {val}")
        newVal_el=val.find('select', attrs={"name":re.compile("newVal$")})
        log.login(f"Found newVal el: {newVal_el}")
        newVal_id = newVal_el['id']
        log.login(f"newVal id: {newVal_id}")
        newVal = driver.find_element("id", newVal_id)
        log.login(f"newVal: {newVal}")
        newVal=Select(newVal)
        newVal.select_by_visible_text(value)
        return True
    except Exception as e:
        log.login(f"Could not select newVal - {e}")
        return False
    
def submit(driver):
    log.login(f"submit fct")
    try:
        submit_button = driver.find_element("xpath", '//input[@type="image" and @src="images/send.gif"]')
        submit_button.click()
        return True
    except Exception as e:
        log.login(f"Could not submit - {e}")
        return False

def find_associated_element(soup, target_text):
    #used for non editable fields
    log.login(f"find_associated_element fct, looking for {target_text}")
    value_cell = find_value_cell(soup, target_text)
    if value_cell is None:
        log.login(f"find_associated_element could not find a value cell for {target_text}")
        return None
    log.login(f"find_associated_element success, returning {value_cell}")
    return value_cell

def visit_webpage_selenium(url, driver):
    log.login("visit_webpage_selenium fct")
    try:
        # Navigate to the webpage
        driver.get(f"http://{url}")
        page_source = driver.page_source

        # Check if the page loaded successfully
        if ("404 Not Found" not in page_source and page_source != None and page_source !=""):
            log.login(f"Successfully visited {url}")
            print("Content:")
            print(page_source)
            return page_source, True
        else:
            log.login(f"Failed to visit {url}. Page not found.")
            return "no answer", False
    except TimeoutException as e:
        log.login(f"Timeout visiting {url}: {e}")
        return "timeout error", False
    
    except WebDriverException as e:
            log.login(f"Web driver exception: {url}: {e}")
            return "access error", False
    
def get_column_number(sheet, target_value):
    log.login(f"get_column_number function, target value: {target_value} in sheet: {sheet}")
    # Iterate over cells in the first row of the sheet
    result = (-1)
    try:
        for cell in sheet[1]:
            # Check if the cell value matches the target value
            if cell.value == target_value:
                # Return the column number (index) of the matching cell
                result = cell.column
                log.login(f"column found: {result}")
        log.login(f"get_column_number function failed, column not found")   
    except Exception as e:
        log.login(f"get_column_number function error : {e}")
    finally:
        log.login(f"get_column_number completed result = {result}")
    return result

def update_xls_prop_sheet(controller, scrape_res, xls, index):
    log.login(f"update_xls_prop_sheet function")
    #if subpages
    try:
        log.login(f"property : {scrape_res}")
        page = scrape_res[0]
        props = scrape_res[1]
        log.login(f"page : {page}, props : {props}, index : {index}")
        OS_info = {'site':controller.site,'Lan':controller.lan,'OS':controller.os,'IP':controller.ip}
        OS_info.update(props)
        props = OS_info.copy()
        #sheet = subpage["Type"]
        if page not in xls.sheetnames:
            xls.create_sheet(page)
        log.login(f"sheet : {page}")
        for property in props:
            column_nb = get_column_number(xls[page], property)
            log.login(f"for property {property}, value is {props[property]}")
            if column_nb < 0:
                header_cells = xls[page][1]
                column_nb = next(
                    (cell.column for cell in header_cells if cell.value is None),
                    len(header_cells) + 1,
                )
                log.login(f"property {property} not found, adding to sheet {page} at column {column_nb}")
                xls[page].cell(row=1, column=(column_nb)).value = property
            xls[page].cell(row=index, column=column_nb).value = props[property]

            log.login(f"update_xls_prop_sheet function complete")
    except Exception as e:
        log.login(f"update_xls_prop_sheet function error : {e}")

def fetch_users(logins):
    #return user, password, pin in strings
    log.login(f"fetch_users function")
    try:
        user_list = load_login_users(logins)
        log.login(f"loaded {len(user_list)} login combinations")
        return user_list
    except Exception as e:
        log.login(f"fetch_users function error : {e}")
        raise

class scraper:
    def __init__(
        self, controller, driver, pages_list, param_list, user_list, output, index,
        page_links=None,
    ):
        log.login(f"scraper object init with pages: {pages_list} and param: {param_list}")
        self.OS = controller
        self.url = controller.ip
        self.driver = driver
        self.pages_list = pages_list
        self.param_list = param_list
        self.user_list = user_list
        self.output = output
        self.scrape_index = index
        self.page_links = page_links or {}
        self.wait = WebDriverWait(self.driver, LOADTIME)  # Wait for a maximum time, in seconds
        for param in self.param_list:
            log.login(f"for param {param}, value is {param_list[param]}")
        log.login(f"scraper object init done")

    def scrape_all(self, pages_list):
        log.login(f"scrape_all fct - properties: {pages_list}")
        try:
            if not self.ctlr_online_test():
                return False, "Controller did not respond"
            if not self.ctlr_login(self.user_list):
                return False, "Access denied"

            unavailable_pages = []
            for page in pages_list:
                log.login(f"scraping page: {page}")
                if not self.scrape_page(page, 0, 2):
                    reason = f"Page is unavailable on this controller: {page}"
                    unavailable_pages.append((page, reason))
                    log.login(reason)
                    record_scan_failure(
                        self.output,
                        [page],
                        self.OS,
                        self.scrape_index,
                        reason,
                    )

            if unavailable_pages:
                log.login(
                    "controller scan completed with unavailable pages: "
                    + ", ".join(page for page, _ in unavailable_pages)
                )

            return True, None
        except Exception as e:
            log.login(f"scrape_all error: {e}")
            return False, "Scan error"

    def scrape_page(self, page, count, max_count, path = ""):
        log.login(f"scrape_page fct: {page}")
        if path == "":
            path = page
        else:
            path = f"{path}_{page}"
        try:
            page_href = self.page_links.get(page)
            if page_href:
                target_url = urljoin(f"http://{self.url}/", page_href)
                self.driver.set_page_load_timeout(NAVIGATION_TIMEOUT)
                self.driver.get(target_url)
            elif not self.open_link_same_tab(By.XPATH, page):
                log.login(f"scrape_page stopped because navigation failed: {page}")
                return False

            try:
                html_content = self.driver.page_source
                unavailable_markers = (
                    "error 403 forbidden",
                    "error 404",
                    "404 not found",
                    "session expired",
                )
                if any(
                    marker in html_content.lower()
                    for marker in unavailable_markers
                ):
                    log.login(
                        f"controller reported the selected page as unavailable: {page}"
                    )
                    return False
                parameter_table, parameters = self.find_param_table(html_content)
            
                all_fields = dict()
                success = bool(parameters)
                if not success:
                    raise ValueError(f"No readable properties found on page: {page}")
                for parameter in parameters:
                    log.login(f"parameter {parameters.index(parameter)}: {parameter}")
                    field = parameter.get_text(strip=True)
                    value, success = self.scrape_element(parameter_table, field)
                    log.login(f"parameter {parameters.index(parameter)}: {field} = {value}")
                    if not success:
                        return False
                    all_fields.update({field : value})
                all_fields.update({"timestamp" : str(datetime.datetime.now())})
            
                if success:
                    update_xls_prop_sheet(self.OS, [path,all_fields], self.output, self.scrape_index)
                    self.driver.back()
                log.login(f"scrape_page fct complete, values: {[path,all_fields]}")
                return success
            except Exception as e:
                log.login(f"scrape_page error: {e}")
                if count < max_count:
                    log.login(f"scrape_page one level deeper")
                    links, links_found = self.get_links()
                    if not links_found or not links:
                        return False
                    count += 1
                    all_success = True
                    for sub in links:
                        log.login(f"sublink is: {sub}")
                        success = self.scrape_page(
                            sub.get_text(" ", strip=True), count, max_count, path
                        )
                        log.login(f"for sublink {sub}, success = {success}")
                        if not success:
                            all_success = False
                    log.login(f"success: {all_success}")
                    return all_success
                else:
                    for _ in range(max_count):
                        self.driver.back()
                    return  False   
        except Exception as e:
            log.login(f"scrape_page error - could not access page : {e}")
            return False
            
    def scrape_element(self, soup, element):
        log.login("scrape_element fct")
        value = ""
        success = True
        try:
            value = find_origVal(soup, element)
        except Exception as e:
            log.login(f"scrape_element error for origVal: {e} - this can be normal if not editable field")
        if value == None:
            try:
                value = find_associated_element(soup, element).get_text(strip=True)
                log.login(f"scrape_element success, non editable field")
            except Exception as e:
                log.login(f"scrape_element error for associated_element: {e}")
                value = "error"
                success = False
        log.login(f"scrape_element fct done, value: {value}, success: {success}")
        return value, success
    
    def find_param_table(self,html_page):
        try:
            log.login(f"find_param_table fct init")
            soup = BeautifulSoup(html_page, 'html.parser')
            parameter_table = soup.find(
                lambda tag: tag.get("id") in self.param_list.values()
                or tag.get("name") in self.param_list.values()
            )
            parameters = (
                parameter_table.find_all("td", class_="pName")
                if parameter_table is not None
                else []
            )
            log.login(
                f"find_param_table fct done, parameter table found: "
                f"{parameter_table is not None}, properties: {len(parameters)}"
            )
            return parameter_table, parameters
        except Exception as e:
            log.login(f"find_param_table fct error: {e}")
            return None, []

    def get_links(self):
        log.login("get_links fct")
        try:
            #html_content = visit_webpage_selenium(f"{url}", self.driver)
            page_src = self.driver.page_source
            #page_link = self.driver.find_element("link text", page)
            #page_link.click()
            #if (html_content[1] == False) : return "visit error", False
            soup = BeautifulSoup(page_src, 'html.parser')
            log.login("content cast into soup")
            mainContent = soup.find(id=['mainContent','maindata'])
            if mainContent is None:
                log.login("get_links could not find the page-content container")
                return [], False
            ablocks = mainContent.find_all('a')
            log.login(f"links: {ablocks}")
            return ablocks, True
        except Exception as e:
            log.login(f"get_links error: {e}")
            return "get_links error", False

    def get_all_pages(self):
        log.login("get_all_pages fct")
        try:
            modules_url = urljoin(f"http://{self.url}/", "modules.htm")
            self.driver.get(modules_url)
            pages = extract_page_links(self.driver.page_source)
            log.login(f"discovered controller pages: {pages}")
            return pages, True
        except Exception as e:
            log.login(f"get_all_pages error: Error getting controller pages: {e}")
            return "get_all_pages error", False

    def ctlr_login(self,user_list):
        log.login(f"ctlr_login fct")
        try:
            if self.ctlr_access_test():
                log.login(f"ctlr_login fct completed: access granted")
                return True

            for index, user in enumerate(user_list):
                log.login(f"access denied, login attempt")
                html_content = visit_webpage_selenium(f"{self.url}/login.htm", self.driver)
                if (html_content[1] == False) : 
                    log.login(f"error: login page access denied")
                    return False
                else:
                    log.login(f"login page accessed succesfully")
                    #log.login(f"page source: {html_content[0]}")
                    write_newVal(html_content[0], "username", str(user[0] or ""), self.driver)
                    write_newVal(html_content[0], "password", str(user[1] or ""), self.driver)
                    login_button = self.driver.find_element("xpath", '//input[@type="submit" and @value="Login"]')
                    login_button.click()

                if self.ctlr_access_test(wait_for_menu=True):
                    if index:
                        user_list.insert(0, user_list.pop(index))
                    log.login(f"ctlr_login fct completed: access granted")
                    return True

            log.login(f"ctlr_login fct completed: access denied")
            return False
        except Exception as e:
            log.login(f"ctlr_login error: Error login into controller: {e}")
            return False

    def ctlr_access_test(self, wait_for_menu=False):
        log.login(f"ctlr_access_test fct")
        try:
            modules_xpath = "//a[@class='mainlink' and contains(translate(text(), 'ABCDEFGHIJKLMNOPQRSTUVWXYZ', 'abcdefghijklmnopqrstuvwxyz'),'modules')]"
            if wait_for_menu:
                page_link = self.wait.until(
                    EC.element_to_be_clickable((By.XPATH, modules_xpath))
                )
            else:
                page_link = EC.element_to_be_clickable(
                    (By.XPATH, modules_xpath)
                )(self.driver)
                if not page_link:
                    log.login("ctlr_access_test: Modules menu is not available")
                    return False
            log.login(f"page_link is: {page_link}")
            page_link.click()
            #page_link = wait.until(EC.visibility_of_element_located((By.LINK_TEXT, "Networks")))
            page_link = self.wait.until(EC.element_to_be_clickable((By.XPATH, "//a[@class='submenu' and contains(translate(text(), 'ABCDEFGHIJKLMNOPQRSTUVWXYZ', 'abcdefghijklmnopqrstuvwxyz'),'networks')]")))
            page_link.click()
            test = True
            self.driver.back()
            log.login(f"ctlr_access_test fct completed. Result: {test}")
            return test
        except Exception as e:
            log.login(f"ctlr_access_test error: {e}")
            log.login(f"page_source is: {self.driver.page_source}")
            log.login(f"ctlr_access_test fct completed. Result: False")
            return False   

    def ctlr_online_test(self):
        log.login(f"ctlr_online_test fct")
        try:
            html_content = visit_webpage_selenium(self.url, self.driver)
            test_rslt = html_content[1]
            log.login(f"ctlr_online_test fct completed : {test_rslt}")    
            return test_rslt
        except Exception as e:
            log.login(f"ctlr_online_test fct error: {e}")
            return False

    def open_link_same_tab(self,by,value):
            log.login(f"open_link_same_tab fct")
            try:
                page_link = self.wait.until(EC.presence_of_element_located((by, f"//a[translate(text(), 'ABCDEFGHIJKLMNOPQRSTUVWXYZ', 'abcdefghijklmnopqrstuvwxyz')='{value.lower()}']")))
                href = page_link.get_attribute("href")
                if not href:
                    log.login(f"open_link_same_tab fct error: link has no href: {value}")
                    return False
                target_url = urljoin(self.driver.current_url, href)
                self.driver.set_page_load_timeout(NAVIGATION_TIMEOUT)
                for attempt in range(1, NAVIGATION_MAX_ATTEMPTS + 1):
                    try:
                        self.driver.get(target_url)
                        log.login(
                            f"open_link_same_tab fct completed on attempt {attempt}: "
                            f"{target_url}"
                        )
                        return True
                    except WebDriverException as e:
                        log.login(
                            f"navigation attempt {attempt}/{NAVIGATION_MAX_ATTEMPTS} "
                            f"failed for {target_url}: {e}"
                        )
                        if attempt == NAVIGATION_MAX_ATTEMPTS:
                            log.login(
                                f"open_link_same_tab fct giving up after "
                                f"{NAVIGATION_MAX_ATTEMPTS} attempts: {target_url}"
                            )
                            return False
                        time.sleep(NAVIGATION_RETRY_DELAY)
            except Exception as e:
                log.login(f"open_link_same_tab fct error: {e}")
                return False
    
class controller:
    def __init__(self, row):
        def identifier(value):
            if pd.isna(value):
                return None
            match = re.search(r"\d+", str(value))
            return int(match.group()) if match else None

        site = row["siteLabel"]
        self.site = "Unassigned" if pd.isna(site) or not str(site).strip() else str(site).strip()
        self.lan = identifier(row["LanNo"])
        self.os = identifier(row["NodeAddress"])
        ip = row["nodeIpAddr"]
        self.ip = None if pd.isna(ip) else str(ip).strip()

class logger:
    def __init__(self, filename):
        self.filename = filename
        self.fp=None   

    def __enter__(self):
        print("__enter__")
        self.fp=open(self.filename,"w")
        self.login("\nnew log started\n************************************\n")
        return self   
    
    def __exit__(self, exc_type, exc_val, exc_tb):
        print("__exit__")
        self.fp.close()


    def login(self,text):
        self.fp.writelines(str(datetime.datetime.now())+" : "+str(text)+"\n")
        self.fp.flush()
        print(str(text))

#____________________________________________
#GUI functions
class replace_interface(tk.Frame):

    def available_properties(self, page):
        if page not in self.page["values"]:
            raise ValueError(f"The selected page is no longer available: {page}")
        properties_path = resource_path(f"json_dat/{page}.json")
        try:
            with open(properties_path, "r") as json_file:
                page_data = json.load(json_file)
        except FileNotFoundError as e:
            raise ValueError(
                f"No replacement-property definitions are available for {page}. "
                "The page may be from a newer controller version."
            ) from e
        if not isinstance(page_data, list) or any(
            not isinstance(row, dict) for row in page_data
        ):
            raise ValueError(f"Invalid property data for page: {page}")
        return sorted({prop for row in page_data for prop in row})

    def prop_drop_down(self, event):
        try:
            property_list = self.available_properties(self.page.get())
            self.prop["values"] = property_list
            self.prop.set("")
            log.login(f"property_list : {property_list}")
        except Exception as e:
            log.login(f"error creating property_list: {e}")
            self.prop["values"] = []
            self.prop.set("")
            messagebox.showerror(
                "Properties unavailable",
                f"Could not load properties for the selected page:\n{e}",
                parent=self.winfo_toplevel(),
            )

    def __init__(self, parent, pages):
        tk.Frame.__init__(self, parent)
        buffer = tk.Frame(self, width=20, height=20)

        #create the frames
        self.original_fr = tk.Frame(self, height = 10, width = 450)
        self.new_fr = tk.Frame(self, height = 10, width = 450)
        self.prop_fr = tk.Frame(self, height = 10, width = 120)
        self.filter_fr = tk.Frame(self, height = 10, width = 120)
        buffer.pack(expand=True)
        self.original_fr.pack(expand=True)
        buffer.pack(expand=True)
        self.new_fr.pack(expand=True)
        buffer.pack(expand=True)
        self.prop_fr.pack(expand=True)
        self.filter_fr.pack(expand=True)

        #create the replacing interface
        old_label = tk.Label(self, text="Replace this:")
        self.replace_this = tk.Entry(self, width = 20)
        new_label = tk.Label(self, text="By this:")
        self.by_this = tk.Entry(self, width = 20)
        old_label.pack(in_=self.original_fr, fill=tk.BOTH, side=tk.LEFT)
        self.replace_this.pack(in_=self.original_fr, fill=tk.BOTH, side=tk.RIGHT)
        new_label.pack(in_=self.new_fr, fill=tk.BOTH, side=tk.LEFT)
        self.by_this.pack(in_=self.new_fr, fill=tk.BOTH, side=tk.RIGHT)

        page_label = tk.Label(self, text="Page:")
        self.page = ttk.Combobox(state="readonly", values=pages)
        self.page.bind("<<ComboboxSelected>>", self.prop_drop_down)
        property_label = tk.Label(self, text="Property:")
        self.prop = ttk.Combobox(values="")
        page_label.pack(in_=self.prop_fr, side=tk.LEFT)
        self.page.pack(in_=self.prop_fr, side=tk.LEFT)
        tk.Frame(self, width=40, height=10).pack(in_=self.prop_fr, side=tk.LEFT)
        property_label.pack(in_=self.prop_fr, side=tk.LEFT)
        self.prop.pack(in_=self.prop_fr, side=tk.LEFT)

        buffer.pack(side=tk.TOP)

class GUI:
    def cancel(self):
        sys.exit()

    def select_login_workbook(self):
        global login_workbook_path

        selected_path = choose_login_workbook(self.root)
        if not selected_path:
            return

        try:
            new_user_list = fetch_users(selected_path)
        except Exception as e:
            log.login(f"error reading selected login workbook {selected_path}: {e}")
            messagebox.showerror(
                "Could not read login workbook",
                f"The selected workbook could not be loaded:\n{e}",
                parent=self.root,
            )
            return

        try:
            save_login_path(selected_path)
        except Exception as e:
            log.login(f"could not remember login workbook path: {e}")
            messagebox.showwarning(
                "Workbook loaded, but not saved",
                f"The login workbook is loaded for this run, but its path could not be saved:\n{e}",
                parent=self.root,
            )

        login_workbook_path = selected_path
        self.user_list = new_user_list
        self.login_path_label.config(
            text=f"Login workbook loaded: {os.path.basename(selected_path)}"
        )
        log.login(f"loaded login workbook: {selected_path}")

    def select_controller_list(self):
        global controller_list_path, os_list

        selected_path = choose_controller_list(self.root)
        if not selected_path:
            return

        try:
            new_data, sheet_name, detected_columns = load_controller_list(
                selected_path, SHEET_NAME
            )
        except Exception as e:
            log.login(f"error reading selected controller list {selected_path}: {e}")
            messagebox.showerror(
                "Could not read controller list",
                f"The selected file could not be loaded:\n{e}",
                parent=self.root,
            )
            return

        try:
            save_controller_path(selected_path)
        except Exception as e:
            log.login(f"could not remember controller list path: {e}")
            messagebox.showwarning(
                "List loaded, but not saved",
                f"The selected list is loaded for this run, but its path could not be saved:\n{e}",
                parent=self.root,
            )

        controller_list_path = selected_path
        os_list = new_data
        self.sites_list = controller_sites(os_list)
        self.list_path_label.config(
            text=f"Controller list loaded: {os.path.basename(selected_path)}"
        )
        log_controller_list_details(sheet_name, detected_columns)
        log.login(f"sites list: {self.sites_list}")

    def save_current_selections(self):
        try:
            save_selections(self.selected_sites, self.selected_properties)
        except Exception as e:
            log.login(f"could not remember site/property selections: {e}")
            messagebox.showwarning(
                "Selections not saved",
                f"The selections are active for this run, but could not be saved:\n{e}",
                parent=self.root,
            )

    def discover_pages(self):
        if not self.selected_sites:
            messagebox.showerror(
                "Select sites first",
                "Select one or more sites before discovering controller pages.",
                parent=self.root,
            )
            return

        discovered = {}
        failures = []
        options = webdriver.EdgeOptions()
        options.page_load_strategy = "eager"
        options.add_argument("ignore-certificate-errors")
        options.add_argument("acceptInsecureCerts")

        try:
            with get_driver(options) as driver:
                for _, row in os_list.iterrows():
                    site_controller = controller(row)
                    if site_controller.site not in self.selected_sites:
                        continue
                    if not site_controller.ip or site_controller.ip.lower() in {
                        "#n/a#",
                        "inv",
                    }:
                        continue

                    site_label = (
                        f"{site_controller.site} - {site_controller.lan}"
                        f"{site_controller.os}"
                    )
                    try:
                        page_scraper = scraper(
                            site_controller,
                            driver,
                            [],
                            PARAMETER_TABLE_LIST,
                            self.user_list,
                            None,
                            0,
                            self.page_links,
                        )
                        if not page_scraper.ctlr_online_test():
                            raise RuntimeError("Controller did not respond.")
                        if not page_scraper.ctlr_login(self.user_list):
                            raise RuntimeError("Controller access was denied.")
                        pages, success = page_scraper.get_all_pages()
                        if not success:
                            raise RuntimeError(str(pages))
                        discovered = merge_page_links(discovered, pages)
                    except Exception as e:
                        log.login(f"page discovery failed for {site_label}: {e}")
                        failures.append(f"{site_label}: {e}")
        except Exception as e:
            log.login(f"could not start page discovery: {e}")
            messagebox.showerror(
                "Page discovery failed",
                f"Could not start page discovery:\n{e}",
                parent=self.root,
            )
            return

        if not discovered:
            details = "\n".join(failures) or "No page links were found."
            messagebox.showerror(
                "No pages discovered",
                "Could not discover pages from the selected sites:\n\n" + details,
                parent=self.root,
            )
            return

        self.discovered_page_links = merge_page_links(
            self.discovered_page_links, discovered
        )
        self.page_links = merge_page_links(self.page_links, discovered)
        self.property_list = list(self.page_links)
        self.replace_bar.page["values"] = self.property_list
        try:
            save_page_links(self.discovered_page_links)
        except Exception as e:
            log.login(f"could not save discovered pages: {e}")
            messagebox.showwarning(
                "Pages found but not saved",
                f"The discovered pages are available for this run, but could not be saved:\n{e}",
                parent=self.root,
            )

        message = f"Found {len(discovered)} page(s); they are now available in the selection menu."
        if failures:
            message += "\n\nSome selected controllers could not be checked:\n"
            message += "\n".join(failures)
            messagebox.showwarning("Page discovery completed", message, parent=self.root)
        else:
            messagebox.showinfo("Page discovery completed", message, parent=self.root)

    def validate_selections(self, require_pages=True):
        global os_list

        try:
            current_data, _, _ = load_controller_list(controller_list_path, SHEET_NAME)
            with open(resource_path("json_dat/pages.json"), "r") as pages_file:
                configured_pages = json.load(pages_file)
            if not isinstance(configured_pages, dict):
                raise ValueError("The scan-page configuration must be a JSON object.")
        except Exception as e:
            log.login(f"could not validate current site/page selections: {e}")
            messagebox.showerror(
                "Could not validate selections",
                f"The controller list or scan-page configuration could not be loaded:\n{e}",
                parent=self.root,
            )
            return False

        os_list = current_data
        self.sites_list = controller_sites(current_data)
        self.page_links = merge_page_links(
            configured_pages, self.discovered_page_links
        )
        self.property_list = list(self.page_links)
        self.replace_bar.page["values"] = self.property_list

        unavailable = find_unavailable_selections(
            self.selected_sites,
            self.selected_properties,
            self.sites_list,
            self.property_list,
        )
        problems = []
        if unavailable["sites"]:
            problems.append(
                "Unavailable site(s): " + ", ".join(unavailable["sites"])
            )
        if require_pages and unavailable["properties"]:
            problems.append(
                "Unavailable scan page(s): " + ", ".join(unavailable["properties"])
            )
        if not self.selected_sites:
            problems.append("Select at least one site.")
        if require_pages and not self.selected_properties:
            problems.append("Select at least one page/property to scan.")

        if problems:
            message = (
                "Please update your selections before continuing:\n\n"
                + "\n".join(problems)
            )
            log.login(message.replace("\n", " "))
            messagebox.showerror("Selections need attention", message, parent=self.root)
            return False
        return True

    def validate_replace_selection(self):
        page = self.replace_bar.page.get()
        prop = self.replace_bar.prop.get()
        try:
            available_properties = self.replace_bar.available_properties(page)
        except Exception as e:
            log.login(f"replace selection is unavailable: {e}")
            messagebox.showerror(
                "Replace selection unavailable",
                f"Please select an available page and property before replacing:\n{e}",
                parent=self.root,
            )
            return False
        if not prop or prop not in available_properties:
            messagebox.showerror(
                "Replace property unavailable",
                "The selected replace property is no longer available. "
                "Choose a current property before replacing.",
                parent=self.root,
            )
            return False
        return True

    def replace(self, scraper, page, prop, old, new, count=0, max_count=2):
            log.login(f"replace fct: for property: {page}/{prop}, replace {old} by {new}")
            try:
                #find right page
                scraper.open_link_same_tab(By.XPATH,page)

                try:
                    #scrape element
                    page_src = scraper.driver.page_source
                    parameter_table, parameters = scraper.find_param_table(page_src)
                    value, success = scraper.scrape_element(parameter_table, prop)
                    log.login(f"found property: {prop} in page :{page}, value is: {value}")
                    if success is not True:
                        raise Exception ("could not find value")

                    if (value == old):
                        log.login(f"old value {old} is to be replaced by {new}")
                        try:
                            select_newVal(page_src, prop, new, scraper.driver)
                        except Exception as e:
                            log.login(f"new value could not be selected: {e}")      
                        try:
                            write_newVal(page_src, prop, new, scraper.driver)
                        except Exception as e:
                            log.login(f"new value could not be written: {e}")     
                        try:
                            submit(scraper.driver)
                        except Exception as e:
                            log.login(f"could not submit: {e}")
                    else:
                          log.login(f"old value {old} not found, nothing replaced")
                    
                    if success:
                        scraper.driver.back()
                    return success    

                except Exception as e:
                            log.login(f"replace error: {e}")
                            if count < max_count:
                                log.login(f"replace one level deeper")
                                count += 1
                                links, success = scraper.get_links()
                                for sub in links:
                                    log.login(f"sublink is: {sub}")
                                    success = self.replace(scraper, sub.text, prop, old, new, count)
                                    log.login(f"for sublink {sub}, success = {success}")
                                    success *= success
                                    log.login(f"after sublink {sub}, success = {success}")
                                log.login(f"success: {success}")
                                return success
                            else:
                                for _ in range(max_count):
                                    scraper.driver.back()
            except Exception as e:
                log.login(f"replace fct error: {e}")
                return False   
            
    def scan(self):
        if not self.validate_selections():
            return

        def execute(self):

            log.login(f"sites to action: {self.selected_sites}")
            log.login(f"pages to read: {self.selected_properties}")

            try:
                log.login("Preparing scan workbook")
                excel_list = create_scan_workbook(controller_list_path, os_list)

                options = webdriver.EdgeOptions()
                options.page_load_strategy = "eager"
                options.add_argument('ignore-certificate-errors')
                options.add_argument('acceptInsecureCerts')
                log.login("Starting Microsoft Edge WebDriver")
                driver = get_driver(options)
                log.login("Microsoft Edge WebDriver started")
            except Exception as e:
                message = f"Could not initialize scan: {e}"
                log.login(message)
                error.login(message)
                messagebox.showerror(
                    "Could not start scan", message, parent=self.root
                )
                return

            with driver:
                try:
                    # Loop through all rows using iterrows()
                    scrape_index = 1
                    failed_controllers = []
                    for index, row in os_list.iterrows():
                        TrendCont = None
                        current_result_index = None
                        scan_success = False
                        failure_queued = False
                        try:
                            log.login("new row of excel sheet")
                            TrendCont = controller(row)
                            contrLogLine = f"{TrendCont.site} - {TrendCont.lan}{TrendCont.os} - {TrendCont.ip}"
                            if TrendCont.site in self.selected_sites and TrendCont.os != 126:
                                log.login(f"controller to check: {contrLogLine}")
                                if not TrendCont.ip or TrendCont.ip.lower() in {"#n/a#", "inv"}:
                                    log.login(f"controller not visitable : {contrLogLine}")
                                else :
                                    scrape_index += 1
                                    current_result_index = scrape_index
                                    os_scraper = scraper(
                                        TrendCont,
                                        driver,
                                        self.selected_properties,
                                        PARAMETER_TABLE_LIST,
                                        self.user_list,
                                        excel_list,
                                        scrape_index,
                                        self.page_links,
                                    )
                                    success, failure_reason = os_scraper.scrape_all(
                                        os_scraper.pages_list
                                    )
                                    scan_success = success
                                    if not success:
                                        failed_controllers.append(
                                            (TrendCont, scrape_index, failure_reason)
                                        )
                                        failure_queued = True
                                        record_scan_failure(
                                            excel_list,
                                            self.selected_properties,
                                            TrendCont,
                                            scrape_index,
                                            failure_reason,
                                        )
                        except Exception as e:
                            log.login(f"Controller failure, skipping controller {row} - "+str(e))
                            if TrendCont is not None:
                                error.login(f"{contrLogLine} could not be accessed")
                                if current_result_index is not None and not scan_success:
                                    if not failure_queued:
                                        failed_controllers.append(
                                            (TrendCont, current_result_index, "Scan error")
                                        )
                                    record_scan_failure(
                                        excel_list,
                                        self.selected_properties,
                                        TrendCont,
                                        current_result_index,
                                        "Scan error",
                                    )
                            else:
                                error.login(f"Controller row could not be read: {e}")

                    def retry_scan(failed_controller, row_index, initial_reason):
                        controller_log = (
                            f"{failed_controller.site} - {failed_controller.lan}"
                            f"{failed_controller.os} - {failed_controller.ip}"
                        )
                        log.login(
                            f"Retrying failed controller read: {controller_log} "
                            f"(initial failure: {initial_reason})"
                        )
                        retry_scraper = scraper(
                            failed_controller,
                            driver,
                            self.selected_properties,
                            PARAMETER_TABLE_LIST,
                            self.user_list,
                            excel_list,
                            row_index,
                            self.page_links,
                        )
                        return retry_scraper.scrape_all(
                            retry_scraper.pages_list
                        )

                    retry_results = retry_failed_controllers(
                        excel_list,
                        self.selected_properties,
                        failed_controllers,
                        retry_scan,
                    )
                    for failed_controller, _, _, retry_success, retry_reason in retry_results:
                        controller_log = (
                            f"{failed_controller.site} - {failed_controller.lan}"
                            f"{failed_controller.os} - {failed_controller.ip}"
                        )
                        if retry_success:
                            log.login(
                                f"Controller read recovered on retry: {controller_log}"
                            )
                        else:
                            error.login(
                                f"{controller_log} failed on retry: {retry_reason}"
                            )
                    try:
                        #add in code for custom output in case of failure
                        excel_list.save(ResultSheet)
                    except Exception as e:
                        log.login(f"Write error: {e}")
                except Exception as e:
                    log.login("Major failure, exiting now - "+str(e))
                driver.close()
                log.login("Done")

        execute(self)

    def replace_selected(self):
        if not self.validate_selections(require_pages=False):
            return
        if not self.validate_replace_selection():
            return
        if not messagebox.askyesno(
            "Confirm replacement",
            "Are you sure you want to write changes to the selected controllers?",
            parent=self.root,
        ):
            return

        try:
            options = webdriver.EdgeOptions()
            options.page_load_strategy = "eager"
            options.add_argument("ignore-certificate-errors")
            options.add_argument("acceptInsecureCerts")
            log.login("Starting Microsoft Edge WebDriver for replacement")
            driver = get_driver(options)
        except Exception as e:
            message = f"Could not initialize replacement: {e}"
            log.login(message)
            error.login(message)
            messagebox.showerror(
                "Could not start replacement", message, parent=self.root
            )
            return

        page = self.replace_bar.page.get()
        prop = self.replace_bar.prop.get()
        old = self.replace_bar.replace_this.get()
        new = self.replace_bar.by_this.get()
        with driver:
            for index, row in os_list.iterrows():
                try:
                    target = controller(row)
                    if target.site not in self.selected_sites or target.os == 126:
                        continue
                    if not target.ip or target.ip.lower() in {"#n/a#", "inv"}:
                        log.login(
                            f"Skipping controller without a usable IP: "
                            f"{target.site} - {target.lan}{target.os}"
                        )
                        continue

                    target_scraper = scraper(
                        target,
                        driver,
                        [page],
                        PARAMETER_TABLE_LIST,
                        self.user_list,
                        None,
                        index,
                        self.page_links,
                    )
                    if not target_scraper.ctlr_online_test():
                        error.login(
                            f"{target.site} - {target.lan}{target.os} - {target.ip} "
                            "could not be reached for replacement"
                        )
                        continue
                    if not target_scraper.ctlr_login(self.user_list):
                        error.login(
                            f"{target.site} - {target.lan}{target.os} - {target.ip} "
                            "could not be accessed for replacement"
                        )
                        continue

                    success = self.replace(target_scraper, page, prop, old, new)
                    log.login(
                        f"Replacement for {target.site} - {target.lan}{target.os} "
                        f"{'completed' if success else 'failed'}"
                    )
                except Exception as e:
                    message = f"Replacement failed for controller row {index}: {e}"
                    log.login(message)
                    error.login(message)
            log.login("Replacement run done")

    def createChkbx(self):
        return GUI.checkbox_list(self)
    
    class checkbox_list:

        def __init__(self, outer_instance):
            self.outer_instance = outer_instance
            self.checkboxes = []
            self.selected_values = []

        def show_checkbox_list(self, ckb_list, selected_values=None):
            self.selected_values = list(selected_values or [])
            
            def confirm_selection(self):
                self.selected_values = [item for item, var in self.checkboxes if var.get()]
                popup.destroy()

            def set_all_selections(selected):
                for var in self.checkboxes:
                    var[1].set(selected)
            
            self.checkboxes = []
            popup = tk.Toplevel(self.outer_instance.root)
            popup.title("Checkbox List")
            

            num_columns = 3
            select_all_button = tk.Button(
                popup,
                text="Select All",
                command=lambda: set_all_selections(True),
            )
            deselect_all_button = tk.Button(
                popup,
                text="Deselect All",
                command=lambda: set_all_selections(False),
            )
            select_all_button.grid(row=0, column=0, padx=4, pady=4, sticky="w")
            deselect_all_button.grid(row=0, column=1, padx=4, pady=4, sticky="w")

            selected_values = set(selected_values or [])
            for i, item in enumerate(ckb_list):
                row = 1 + i // num_columns
                column = i % num_columns
                var = tk.BooleanVar(value=item in selected_values)
                checkbtn = tk.Checkbutton(popup, text=item, variable=var)
                checkbtn.grid(row=row, column=column, sticky="w")
                self.checkboxes.append((item, var))

            confirm_button = tk.Button(popup, text="Confirm", command=lambda: confirm_selection(self))
            confirm_button.grid(
                row=1 + (len(ckb_list) + num_columns - 1) // num_columns,
                columnspan=num_columns,
                pady=10,
            )

            popup.grab_set()  # Make the popup modal
            popup.wait_window()  # Wait for the popup window to close
            log.login(f"selected values : {self.selected_values}")
            
            return self.selected_values

    def select_property(self, property_list):
       property_chkbx = self.checkbox_list(self)
       log.login(f"self.selected_properties: {self.selected_properties}")
       self.selected_properties = property_chkbx.show_checkbox_list(
           property_list, self.selected_properties
       )
       self.save_current_selections()
       log.login(f"self.selected_properties: {self.selected_properties}")

    def select_sites(self, sites_list):
        sites_chkbx = self.checkbox_list(self)
        log.login(f"self.selected_sites: {self.selected_sites}")
        self.selected_sites = sites_chkbx.show_checkbox_list(
            sites_list, self.selected_sites
        )
        self.save_current_selections()
        log.login(f"self.selected_sites: {self.selected_sites}")
    
    def toggle_replace_interface(self):
        if self.replace_interface_open:
            self.replace_bar.pack_forget()
            self.replace_interface_open = False
            return

        if not self.validate_selections(require_pages=False):
            return
        self.replace_bar.pack(side=tk.TOP, fill=tk.BOTH, expand=True)
        self.replace_interface_open = True

    def __init__(
        self, sites_list, property_list, selected_list_path,
        selected_login_path, login_users, root=None, page_links=None
    ):
        self.sites_list = sites_list
        try:
            self.discovered_page_links = load_saved_page_links()
        except Exception as e:
            log.login(f"could not load saved discovered pages: {e}")
            self.discovered_page_links = {}
        self.page_links = merge_page_links(
            page_links or {}, self.discovered_page_links
        )
        self.property_list = list(self.page_links) or property_list
        try:
            saved_selections = load_saved_selections()
        except Exception as e:
            log.login(f"could not load saved site/property selections: {e}")
            messagebox.showwarning(
                "Selections not loaded",
                f"Previously saved selections could not be loaded:\n{e}",
                parent=root,
            )
            saved_selections = {"sites": [], "properties": []}
        self.selected_sites = saved_selections["sites"]
        self.selected_properties = saved_selections["properties"]
                    
        #fetch users once
        self.user_list = login_users

        #Tkinter GUI
        if root is None:
            root = tk.Tk()
        if self.discovered_page_links and self.property_list != property_list:
            log.login(
                f"loaded {len(self.discovered_page_links)} previously discovered pages"
            )
        root.title("Trend Alarm destination crawler")
        root.minsize(920, 300)
        #root.geometry("920x300")

        
        # create the main sections of the layout, 
        # and lay them out
        self.replace_bar = replace_interface(root,self.property_list)
        self.replace_button = tk.Button(
            self.replace_bar, text="Replace", width=16, command=self.replace_selected
        )
        self.replace_button.pack(side=tk.BOTTOM, anchor=tk.E, padx=8, pady=4)
        self.replace_interface_open = False
        top = tk.Frame(root, padx=12, pady=10)
        middle = tk.Frame(root, padx=12, pady=8)
        bottom = tk.Frame(root, padx=12, pady=8)
        top.pack(side=tk.TOP, fill=tk.X)
        middle.pack(side=tk.TOP, fill=tk.X)
        bottom.pack(side=tk.BOTTOM, fill=tk.X)


        # create the widgets for the top part of the GUI,
        # and lay them out
        s = tk.Button(middle, text="Select sites", width=16, command=lambda: self.select_sites(self.sites_list))
        p = tk.Button(middle, text="Select properties", width=16, command=lambda: self.select_property(self.property_list))
        e = tk.Button(middle, text="Scan", width=16, command=self.scan)
        r = tk.Button(
            middle,
            text="Replace Interface",
            width=16,
            command=self.toggle_replace_interface,
        )
        l = tk.Button(middle, text="Leave", width=12, command=self.cancel)
        options_button = tk.Menubutton(
            middle, text="Options", width=12, relief=tk.RAISED, direction="below"
        )
        options_menu = tk.Menu(options_button, tearoff=False)
        options_menu.add_command(
            label="Select controller list", command=self.select_controller_list
        )
        options_menu.add_command(
            label="Select logins", command=self.select_login_workbook
        )
        options_menu.add_command(
            label="Discover properties", command=self.discover_pages
        )
        options_button.configure(menu=options_menu)

        for button in (s, p, e, r, options_button, l):
            button.pack(in_=middle, side=tk.LEFT, padx=4, pady=4, ipady=8)

        # create the widgets for the bottom part of the GUI,
        # and lay them out
        global path
        path = tk.Label(
            top,
            text=(
                "Choose the sites and properties to scan, then select Scan. "
                "To make changes, open Replace Interface and select Replace."
            ),
            anchor="w",
            justify=tk.LEFT,
            wraplength=880,
            font=("Segoe UI", 10),
            padx=10,
            pady=8,
        )
        path.pack(fill=tk.X)
        status = tk.Frame(bottom, relief=tk.GROOVE, borderwidth=1, padx=8, pady=4)
        status.pack(fill=tk.X)
        self.list_path_label = tk.Label(
            status,
            text=f"Controller list loaded: {os.path.basename(selected_list_path)}",
            anchor="w",
            justify=tk.LEFT,
            wraplength=860,
            font=("Segoe UI", 10),
            padx=4,
            pady=4,
        )
        self.list_path_label.pack(fill=tk.X)
        self.login_path_label = tk.Label(
            status,
            text=f"Login workbook loaded: {os.path.basename(selected_login_path)}",
            anchor="w",
            justify=tk.LEFT,
            wraplength=860,
            font=("Segoe UI", 10),
            padx=4,
            pady=4,
        )
        self.login_path_label.pack(fill=tk.X)
    
        self.root = root

        

#__________________________________________________________________________
# main 
with logger(LogFile) as log, logger(ErrorLog) as error:
    picker_root = tk.Tk()
    picker_root.withdraw()

    try:
        saved_path = load_saved_controller_path()
    except Exception as e:
        log.login(f"could not read saved controller-list path: {e}")
        saved_path = None

    controller_list_path = saved_path
    while True:
        if controller_list_path and os.path.isfile(controller_list_path):
            try:
                os_list, selected_sheet, detected_columns = load_controller_list(
                    controller_list_path, SHEET_NAME
                )
                log_controller_list_details(selected_sheet, detected_columns)
                break
            except Exception as e:
                log.login(f"error reading controller list {controller_list_path}: {e}")
                messagebox.showerror(
                    "Could not read controller list",
                    f"The saved list could not be loaded:\n{e}\n\nPlease select another file.",
                    parent=picker_root,
                )
        elif controller_list_path:
            log.login(f"saved controller list not found: {controller_list_path}")

        controller_list_path = choose_controller_list(picker_root)
        if not controller_list_path:
            log.login("controller-list selection cancelled; exiting")
            messagebox.showinfo(
                "Controller list required",
                "Select a CSV or Excel controller list to continue.",
                parent=picker_root,
            )
            picker_root.destroy()
            raise SystemExit(0)

    try:
        save_controller_path(controller_list_path)
    except Exception as e:
        log.login(f"could not remember controller list path: {e}")
        messagebox.showwarning(
            "List loaded, but not saved",
            f"The list is loaded for this run, but its path could not be saved:\n{e}",
            parent=picker_root,
        )

    try:
        login_workbook_path = load_saved_login_path()
    except Exception as e:
        log.login(f"could not read saved login-workbook path: {e}")
        login_workbook_path = None

    if not login_workbook_path:
        login_workbook_path = loginsFile

    while True:
        if login_workbook_path and os.path.isfile(login_workbook_path):
            try:
                initial_user_list = fetch_users(login_workbook_path)
                break
            except Exception as e:
                log.login(f"error reading login workbook {login_workbook_path}: {e}")
                messagebox.showerror(
                    "Could not read login workbook",
                    f"The login workbook could not be loaded:\n{e}\n\nPlease select another file.",
                    parent=picker_root,
                )
        elif login_workbook_path:
            log.login(f"saved login workbook not found: {login_workbook_path}")

        login_workbook_path = choose_login_workbook(picker_root)
        if not login_workbook_path:
            log.login("login-workbook selection cancelled; exiting")
            messagebox.showinfo(
                "Login workbook required",
                "Select an Excel login workbook to continue.",
                parent=picker_root,
            )
            picker_root.destroy()
            raise SystemExit(0)

    try:
        save_login_path(login_workbook_path)
    except Exception as e:
        log.login(f"could not remember login-workbook path: {e}")
        messagebox.showwarning(
            "Workbook loaded, but not saved",
            f"The login workbook is loaded for this run, but its path could not be saved:\n{e}",
            parent=picker_root,
        )

    unique_Sites = controller_sites(os_list)
    log.login(f"sites list: {unique_Sites}")

    with open(resource_path('json_dat/pages.json'), 'r') as json_file:
        pages = json.load(json_file)
        property_list = list(pages)
        log.login(f"property_list : {property_list}")

    #init mode
    gui = GUI(
        unique_Sites,
        property_list,
        controller_list_path,
        login_workbook_path,
        initial_user_list,
        root=picker_root,
        page_links=pages,
    )
    gui.root.deiconify()
    gui.root.mainloop()
    