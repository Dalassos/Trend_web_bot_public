import os
import builtins
import re
import json
import sys

import datetime
import time

import pandas as pd
from controller_list import (
    CONTROLLER_COLUMNS,
    load_controller_list,
    load_saved_controller_path,
    load_saved_login_path,
    load_saved_discovered_pages,
    load_saved_selections,
    find_unavailable_selections,
    save_discovered_pages,
    save_selections,
    save_controller_path,
    save_login_path,
)
from login_workbook import is_encrypted_workbook, load_login_users
from scan_results import (
    create_scan_workbook,
    order_scan_sheets,
    record_scan_failure,
    record_scan_status,
    record_missing_subproperty_rows,
    remove_empty_scan_placeholder,
    page_scan_outcome,
    retry_failed_controllers,
    write_scan_properties,
)
from login_form import (
    fill_and_submit_login_form,
    login_form_present,
    wait_for_login_form_to_disappear,
)

import requests
from selenium import webdriver
from selenium.common.exceptions import (
    StaleElementReferenceException,
    TimeoutException,
    WebDriverException,
)
from selenium.webdriver.support.select import Select
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.edge.service import Service

from bs4 import BeautifulSoup
from trend_html import find_value_cell, is_login_page, page_response_error
from page_catalog import extract_page_names, has_modules_menu, merge_page_names
from page_navigation import (
    click_visible_link,
    has_visible_menu_links,
    wait_for_page_change,
)

import tkinter as tk
from tkinter import ttk
from tkinter import filedialog, messagebox, simpledialog
from tkinter import ttk


#____________________________________________
#Constants

SHEET_NAME = 'Trend_OS_full_list'
OUTPUT = 'scan_results_'+str(datetime.datetime.now()).split('.')[0].replace(' ','').replace(':','').replace('-','')+'.xlsx'
LOGIN_FILE = 'OS_logins.xlsx'
PARAMETER_TABLE_LIST = {'id':'parameterTable', 'name':'Adjust'}
LOADTIME = 1.8 #used for wait time before scanning/testing page
NAVIGATION_TIMEOUT = 15
RETRY_TIMEOUT = 30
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


def load_login_workbook_for_run(path, parent):
    password = None
    if is_encrypted_workbook(path):
        password = simpledialog.askstring(
            "Login workbook password",
            "Enter the password to open the login workbook:",
            show="*",
            parent=parent,
        )
        if password is None:
            return None
    return fetch_users(path, password)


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

def visit_webpage_selenium(url, driver, timeout=NAVIGATION_TIMEOUT):
    log.login("visit_webpage_selenium fct")
    try:
        # Navigate to the webpage
        driver.set_page_load_timeout(timeout)
        driver.get(f"http://{url}")
        page_source = driver.page_source

        # Check if the page loaded successfully
        if ("404 Not Found" not in page_source and page_source != None and page_source !=""):
            log.login("Controller page loaded successfully.")
            return page_source, True
        else:
            log.login("Controller page did not return usable content.")
            return "no answer", False
    except TimeoutException as e:
        log.login(f"Timed out loading controller page ({type(e).__name__}).")
        return "timeout error", False
    
    except WebDriverException as e:
            log.login(f"WebDriver failed loading controller page ({type(e).__name__}).")
            return "access error", False
    
def update_xls_prop_sheet(controller, scrape_res, xls, index):
    log.login(f"update_xls_prop_sheet function")
    page, properties = scrape_res
    log.login(f"page : {page}, props : {properties}, index : {index}")
    write_scan_properties(xls, page, controller, properties, index)
    log.login("update_xls_prop_sheet function complete")

def fetch_users(logins, password=None):
    #return user, password, pin in strings
    log.login(f"fetch_users function")
    try:
        user_list = load_login_users(logins, password)
        log.login(f"loaded {len(user_list)} login combinations")
        return user_list
    except Exception as e:
        log.login(f"fetch_users function error ({type(e).__name__})")
        raise

class scraper:
    def __init__(
        self,
        controller,
        driver,
        pages_list,
        param_list,
        user_list,
        output,
        index,
        retry=False,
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
        self.navigation_timeout = RETRY_TIMEOUT if retry else NAVIGATION_TIMEOUT
        self.load_timeout = RETRY_TIMEOUT if retry else LOADTIME
        self.last_page_failure = None
        self.last_login_failure = None
        self.page_failures = []
        self.subpage_failures = []
        self.subpage_successes = set()
        self.wait = WebDriverWait(self.driver, self.load_timeout)
        for param in self.param_list:
            log.login(f"for param {param}, value is {param_list[param]}")
        log.login(f"scraper object init done")

    def scrape_all(self, pages_list):
        log.login(f"scrape_all fct - properties: {pages_list}")
        try:
            self.page_failures = []
            self.subpage_failures = []
            self.subpage_successes = set()
            if not self.ctlr_online_test():
                return False, "Controller did not respond"
            if not self.ctlr_login(self.user_list):
                return False, self.last_login_failure or "Access denied"

            page_failures = []
            for page in pages_list:
                log.login(f"scraping page: {page}")
                self.last_page_failure = None
                if not self.scrape_page(page, 0, 2):
                    detail = self.last_page_failure or "No readable page data was returned."
                    reason = f"Could not read page {page}: {detail}"
                    page_failures.append((page, reason))
                    log.login(reason)
                    has_subpage_activity = any(
                        failed_path.startswith(f"{page}_")
                        for failed_path, _ in self.subpage_failures
                    ) or any(
                        subpage_path.startswith(f"{page}_")
                        for subpage_path in self.subpage_successes
                    )
                    if not has_subpage_activity:
                        record_scan_failure(
                            self.output,
                            [page],
                            self.OS,
                            self.scrape_index,
                            reason,
                        )

            self.page_failures = page_failures
            if page_failures:
                log.login(
                    "controller scan completed with page failures: "
                    + ", ".join(page for page, _ in page_failures)
                )
            return page_scan_outcome(page_failures)
        except Exception as e:
            log.login(f"scrape_all error: {e}")
            return False, "Scan error"

    def scrape_page(self, page, count, max_count, path = ""):
        log.login(f"scrape_page fct: {page}")
        is_top_level = path == ""
        page_opened = False

        def restore_parent():
            nonlocal page_opened
            if not page_opened:
                return True
            page_opened = False
            return self.return_to_parent()

        def record_subpage_failure(reason):
            if count == 0:
                return
            failure = (path, reason)
            if failure in self.subpage_failures:
                return
            self.subpage_failures.append(failure)
            record_scan_failure(
                self.output,
                [path],
                self.OS,
                self.scrape_index,
                f"Could not read subproperty {path}: {reason}",
            )

        if path == "":
            path = page
        else:
            path = f"{path}_{page}"
        try:
            if not self.open_link_same_tab(
                page,
                menu_page=is_top_level,
                content_page=not is_top_level,
            ):
                log.login(f"scrape_page stopped because navigation failed: {page}")
                self.last_page_failure = "Could not navigate to the selected page link."
                record_subpage_failure(self.last_page_failure)
                return False
            page_opened = True

            html_content = self.driver.page_source
            response_error = page_response_error(html_content)
            if response_error:
                log.login(f"controller rejected page {page}: {response_error}")
                self.last_page_failure = response_error
                record_subpage_failure(response_error)
                if not restore_parent():
                    self.last_page_failure = (
                        "Could not return to the parent page after scanning."
                    )
                record_subpage_failure(self.last_page_failure)
                return False

            parameter_table, parameters = self.find_param_table(html_content)
            if parameters:
                all_fields = dict()
                for parameter in parameters:
                    log.login(f"parameter {parameters.index(parameter)}: {parameter}")
                    field = parameter.get_text(strip=True)
                    value, success = self.scrape_element(parameter_table, field)
                    log.login(f"parameter {parameters.index(parameter)}: {field} = {value}")
                    if not success:
                        self.last_page_failure = f"Could not read property: {field}."
                        record_subpage_failure(self.last_page_failure)
                        restore_parent()
                        return False
                    all_fields.update({field: value})
                all_fields.update({"timestamp": str(datetime.datetime.now())})
                update_xls_prop_sheet(
                    self.OS,
                    [path, all_fields],
                    self.output,
                    self.scrape_index,
                )
                if not restore_parent():
                    self.last_page_failure = (
                        "Could not return to the parent page after scanning."
                    )
                    record_subpage_failure(self.last_page_failure)
                    return False
                if count > 0:
                    self.subpage_successes.add(path)
                log.login(f"scrape_page fct complete, values: {[path,all_fields]}")
                return True

            self.last_page_failure = (
                f"No readable properties were found on page {page}."
            )
            if count >= max_count:
                record_subpage_failure(self.last_page_failure)
                restore_parent()
                return False

            log.login("scrape_page one level deeper")
            links, links_found = self.get_links()
            if not links_found or not links:
                self.last_page_failure = (
                    "The page contained no readable properties or subpages."
                )
                record_subpage_failure(self.last_page_failure)
                restore_parent()
                return False

            all_success = True
            for sub in links:
                log.login(f"sublink is: {sub}")
                success = self.scrape_page(
                    sub.get_text(" ", strip=True), count + 1, max_count, path
                )
                log.login(f"for sublink {sub}, success = {success}")
                if not success:
                    all_success = False
            log.login(f"success: {all_success}")
            if not all_success and self.last_page_failure is None:
                self.last_page_failure = (
                    "One or more nested pages could not be read."
                )
            if not restore_parent():
                self.last_page_failure = (
                    "Could not return to the parent page after scanning "
                    "nested pages."
                )
                record_subpage_failure(self.last_page_failure)
                return False
            return all_success
        except Exception as e:
            log.login(f"scrape_page error - could not access page : {e}")
            if self.last_page_failure is None:
                self.last_page_failure = str(e)
            restore_parent()
            record_subpage_failure(self.last_page_failure)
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
            if not self.open_modules_menu():
                raise RuntimeError(
                    "Could not open the controller Modules menu by clicking its link."
                )
            WebDriverWait(
                self.driver,
                NAVIGATION_TIMEOUT,
                ignored_exceptions=(StaleElementReferenceException,),
            ).until(
                lambda driver: (
                    has_modules_menu(driver.page_source)
                    and has_visible_menu_links(driver)
                )
            )
            pages = extract_page_names(self.driver.page_source)
            if not pages:
                raise ValueError("The controller Modules menu contains no page links.")
            log.login(f"discovered controller pages: {pages}")
            return pages, True
        except TimeoutException:
            message = (
                "The controller Modules menu did not load. The controller may have "
                "redirected, the session may have expired, or its menu markup may differ."
            )
            log.login(f"get_all_pages error: {message}")
            return message, False
        except Exception as e:
            log.login(f"get_all_pages error: Error getting controller pages: {e}")
            return f"Could not read controller Modules menu: {e}", False

    def ctlr_login(self,user_list):
        log.login(f"ctlr_login fct")
        try:
            self.last_login_failure = None
            if self.ctlr_access_test():
                log.login(f"ctlr_login fct completed: access granted")
                return True

            for index, user in enumerate(user_list):
                attempt = index + 1
                attempt_started = time.perf_counter()
                self.last_login_failure = None
                log.login(
                    f"Login attempt {attempt}/{len(user_list)}: opening the login page."
                )
                html_content = visit_webpage_selenium(
                    f"{self.url}/login.htm",
                    self.driver,
                    self.navigation_timeout,
                )
                if not html_content[1]:
                    self.last_login_failure = (
                        "Could not load the controller login page."
                    )
                    log.login(f"Login attempt stopped: {self.last_login_failure}")
                    return False

                login_page_url = self.driver.current_url
                try:
                    submitted, detail = fill_and_submit_login_form(
                        self.driver,
                        str(user[0] or ""),
                        str(user[1] or ""),
                        str(user[2] or "") if len(user) > 2 else "",
                    )
                except Exception as e:
                    self.last_login_failure = (
                        f"Could not populate the login form ({type(e).__name__})."
                    )
                    log.login(f"Login attempt stopped: {self.last_login_failure}")
                    return False
                if not submitted:
                    self.last_login_failure = detail
                    log.login(f"Login attempt stopped: {detail}")
                    return False
                log.login(
                    f"Login attempt {attempt}/{len(user_list)}: {detail} "
                    f"URL changed: {self.driver.current_url != login_page_url}."
                )

                try:
                    wait_for_login_form_to_disappear(
                        self.driver, self.load_timeout
                    )
                except TimeoutException:
                    self.last_login_failure = (
                        "The controller still displayed its login form after submission."
                    )
                    log.login(
                        f"Login attempt {attempt}/{len(user_list)} was not confirmed: "
                        f"{self.last_login_failure} "
                        f"Elapsed: {time.perf_counter() - attempt_started:.2f}s."
                    )
                    continue

                log.login(
                    f"Login attempt {attempt}/{len(user_list)}: login form disappeared "
                    "after submission; checking the authenticated page. "
                    f"Elapsed: {time.perf_counter() - attempt_started:.2f}s."
                )
                if self.ctlr_access_test():
                    if index:
                        user_list.insert(0, user_list.pop(index))
                    log.login(f"ctlr_login fct completed: access granted")
                    return True
                log.login(
                    f"Login attempt {attempt}/{len(user_list)}: credentials were "
                    f"submitted, but authentication was not verified: "
                    f"{self.last_login_failure}"
                )

            failure = self.last_login_failure or "Access denied"
            log.login(f"ctlr_login fct completed: {failure}")
            return False
        except Exception as e:
            log.login(
                f"ctlr_login failed ({type(e).__name__}); "
                "exception details omitted to protect credentials."
            )
            self.last_login_failure = (
                f"Login/access check failed ({type(e).__name__})."
            )
            return False

    def ctlr_access_test(self):
        log.login(f"ctlr_access_test fct")
        try:
            page_source = self.driver.page_source
            if login_form_present(self.driver) or is_login_page(page_source):
                self.last_login_failure = (
                    "The controller login form is still visible."
                )
                log.login(f"ctlr_access_test failed: {self.last_login_failure}")
                return False
            response_error = page_response_error(page_source)
            if response_error:
                self.last_login_failure = response_error
                log.login(f"ctlr_access_test failed: {response_error}")
                return False

            modules_xpath = (
                "//a[@class='mainlink' and contains(translate(text(), "
                "'ABCDEFGHIJKLMNOPQRSTUVWXYZ', 'abcdefghijklmnopqrstuvwxyz'),'modules')]"
            )
            self.wait.until(
                EC.element_to_be_clickable((By.XPATH, modules_xpath))
            )
            self.last_login_failure = None
            log.login("ctlr_access_test completed: Modules link is available.")
            return True
        except TimeoutException:
            self.last_login_failure = (
                f"The Modules link was not available within "
                f"{self.load_timeout} seconds."
            )
            log.login(f"ctlr_access_test failed: {self.last_login_failure}")
            return False
        except Exception as e:
            self.last_login_failure = (
                f"Could not verify the authenticated page ({type(e).__name__})."
            )
            log.login(f"ctlr_access_test failed: {self.last_login_failure}")
            return False   

    def ctlr_online_test(self):
        log.login(f"ctlr_online_test fct")
        try:
            html_content = visit_webpage_selenium(
                self.url,
                self.driver,
                self.navigation_timeout,
            )
            test_rslt = html_content[1]
            log.login(f"ctlr_online_test fct completed : {test_rslt}")    
            return test_rslt
        except Exception as e:
            log.login(f"ctlr_online_test fct error: {e}")
            return False

    def open_modules_menu(self):
        try:
            try:
                if (
                    has_modules_menu(self.driver.page_source)
                    and has_visible_menu_links(self.driver)
                ):
                    return True
            except StaleElementReferenceException:
                log.login(
                    "Modules menu changed while checking it; retrying through "
                    "the visible Modules link."
                )

            self.driver.set_page_load_timeout(self.navigation_timeout)
            click_visible_link(
                self.driver, "Modules", timeout=self.load_timeout
            )
            WebDriverWait(
                self.driver,
                self.navigation_timeout,
                ignored_exceptions=(StaleElementReferenceException,),
            ).until(
                lambda driver: (
                    has_modules_menu(driver.page_source)
                    and has_visible_menu_links(driver)
                )
            )
            log.login("Opened the controller Modules menu by clicking its link.")
            return True
        except TimeoutException:
            log.login(
                "Could not open the controller Modules menu: "
                "its link or menu did not appear in time."
            )
            return False
        except WebDriverException as e:
            log.login(
                f"Could not open the controller Modules menu "
                f"({type(e).__name__})."
            )
            return False

    def open_link_same_tab(
        self, value, menu_page=False, content_page=False
    ):
        log.login(f"open_link_same_tab fct: clicking visible link {value}")
        try:
            if menu_page and not self.open_modules_menu():
                return False

            self.driver.set_page_load_timeout(self.navigation_timeout)
            previous_url = self.driver.current_url
            previous_source = self.driver.page_source
            click_visible_link(
                self.driver,
                value,
                timeout=self.navigation_timeout,
                menu_only=menu_page,
                content_only=content_page,
            )
            wait_for_page_change(
                self.driver,
                previous_url,
                previous_source,
                self.navigation_timeout,
            )
            log.login(f"Clicked visible link for page: {value}")
            return True
        except TimeoutException:
            scope = "Modules menu" if menu_page else "current page"
            log.login(
                f"Could not find one visible link named {value} in the {scope}."
            )
            return False
        except WebDriverException as e:
            log.login(
                f"Could not click page link {value} ({type(e).__name__})."
            )
            return False

    def return_to_parent(self):
        try:
            previous_url = self.driver.current_url
            previous_source = self.driver.page_source
            self.driver.back()
            wait_for_page_change(
                self.driver,
                previous_url,
                previous_source,
                self.navigation_timeout,
            )
            return True
        except (TimeoutException, WebDriverException) as e:
            log.login(
                f"Could not return to the parent page "
                f"({type(e).__name__})."
            )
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
            save_login_path(selected_path)
        except Exception as e:
            log.login(f"could not remember login workbook path: {e}")
            messagebox.showwarning(
                "Workbook selected, but not saved",
                f"The login workbook is selected for this run, but its path could not be saved:\n{e}",
                parent=self.root,
            )

        login_workbook_path = selected_path
        self.user_list = None
        self.login_path_label.config(
            text=f"Login workbook selected: {os.path.basename(selected_path)}"
        )
        log.login("selected login workbook; credentials will load when needed")

    def ensure_login_users(self):
        global login_workbook_path

        if self.user_list is not None:
            return True
        if not login_workbook_path or not os.path.isfile(login_workbook_path):
            messagebox.showerror(
                "Login workbook required",
                "Select an available login workbook before continuing.",
                parent=self.root,
            )
            return False

        try:
            user_list = load_login_workbook_for_run(
                login_workbook_path, self.root
            )
        except Exception as e:
            log.login(f"error reading login workbook ({type(e).__name__})")
            messagebox.showerror(
                "Could not read login workbook",
                f"The login workbook could not be loaded:\n{e}",
                parent=self.root,
            )
            return False

        if user_list is None:
            return False
        self.user_list = user_list
        self.login_path_label.config(
            text=f"Login workbook ready: {os.path.basename(login_workbook_path)}"
        )
        return True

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
        if not self.ensure_login_users():
            return

        discovered = []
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
                        )
                        if not page_scraper.ctlr_online_test():
                            raise RuntimeError("Controller did not respond.")
                        if not page_scraper.ctlr_login(self.user_list):
                            raise RuntimeError("Controller access was denied.")
                        pages, success = page_scraper.get_all_pages()
                        if not success:
                            raise RuntimeError(str(pages))
                        discovered = merge_page_names(discovered, pages)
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
            details = "\n".join(failures) or "No page names were found."
            messagebox.showerror(
                "No pages discovered",
                "Could not discover pages from the selected sites:\n\n" + details,
                parent=self.root,
            )
            return

        self.discovered_pages = merge_page_names(
            self.discovered_pages, discovered
        )
        self.property_list = merge_page_names(self.property_list, discovered)
        self.replace_bar.page["values"] = self.property_list
        try:
            save_discovered_pages(self.discovered_pages)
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
            if isinstance(configured_pages, dict):
                configured_pages = list(configured_pages)
            if not isinstance(configured_pages, list) or any(
                not isinstance(page, str) for page in configured_pages
            ):
                raise ValueError("The scan-page configuration must be a list of names.")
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
        self.property_list = merge_page_names(
            configured_pages, self.discovered_pages
        )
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
                scraper.open_link_same_tab(page, menu_page=True)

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
        if not self.ensure_login_users():
            return

        def execute(self):

            log.login(f"sites to action: {self.selected_sites}")
            log.login(f"pages to read: {self.selected_properties}")

            try:
                log.login("Preparing scan workbook")
                excel_list = create_scan_workbook(self.selected_properties)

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
                    failed_subpage_paths_by_row = {}
                    scanned_controllers = {}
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
                                    scanned_controllers[scrape_index] = TrendCont
                                    os_scraper = scraper(
                                        TrendCont,
                                        driver,
                                        self.selected_properties,
                                        PARAMETER_TABLE_LIST,
                                        self.user_list,
                                        excel_list,
                                        scrape_index,
                                    )
                                    success, failure_reason = os_scraper.scrape_all(
                                        os_scraper.pages_list
                                    )
                                    scan_success = success
                                    if not success:
                                        if os_scraper.subpage_failures:
                                            failed_subpage_paths_by_row[
                                                scrape_index
                                            ] = list(
                                                dict.fromkeys(
                                                    path
                                                    for path, _ in os_scraper.subpage_failures
                                                )
                                            )
                                            failed_controllers.append(
                                                (TrendCont, scrape_index, failure_reason)
                                            )
                                            failure_queued = True
                                            log.login(
                                                "Subproperty failures were recorded; "
                                                "queuing one controller retry."
                                            )
                                        elif os_scraper.page_failures:
                                            log.login(
                                                "Page-level failures were recorded; "
                                                "skipping controller-level retry."
                                            )
                                        else:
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
                            retry=True,
                        )
                        result = retry_scraper.scrape_all(
                            retry_scraper.pages_list
                        )
                        recovered_subpages = [
                            path
                            for path in failed_subpage_paths_by_row.get(
                                row_index, []
                            )
                            if path in retry_scraper.subpage_successes
                        ]
                        if recovered_subpages:
                            record_scan_status(
                                excel_list,
                                recovered_subpages,
                                row_index,
                                "Recovered on retry",
                            )
                        return result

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
                        record_missing_subproperty_rows(
                            excel_list,
                            self.selected_properties,
                            scanned_controllers,
                        )
                        remove_empty_scan_placeholder(excel_list)
                        order_scan_sheets(
                            excel_list,
                            self.selected_properties,
                        )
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
        if not self.ensure_login_users():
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
        selected_login_path, login_users, root=None
    ):
        self.sites_list = sites_list
        try:
            self.discovered_pages = load_saved_discovered_pages()
        except Exception as e:
            log.login(f"could not load saved discovered pages: {e}")
            self.discovered_pages = []
        self.property_list = merge_page_names(
            property_list, self.discovered_pages
        )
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
                    
        # Credentials are loaded only when an authenticated action is requested.
        self.user_list = login_users

        #Tkinter GUI
        if root is None:
            root = tk.Tk()
        if self.discovered_pages and self.property_list != property_list:
            log.login(
                f"loaded {len(self.discovered_pages)} previously discovered pages"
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
            text=f"Login workbook selected: {os.path.basename(selected_login_path)}",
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
            break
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

    initial_user_list = None

    try:
        save_login_path(login_workbook_path)
    except Exception as e:
        log.login(f"could not remember login-workbook path: {e}")
        messagebox.showwarning(
            "Workbook selected, but not saved",
            f"The login workbook is selected for this run, but its path could not be saved:\n{e}",
            parent=picker_root,
        )

    unique_Sites = controller_sites(os_list)
    log.login(f"sites list: {unique_Sites}")

    with open(resource_path('json_dat/pages.json'), 'r') as json_file:
        property_list = json.load(json_file)
        if isinstance(property_list, dict):
            property_list = list(property_list)
        if not isinstance(property_list, list) or any(
            not isinstance(page, str) for page in property_list
        ):
            raise ValueError("The bundled page catalog must be a list of names.")
        log.login(f"property_list : {property_list}")

    #init mode
    gui = GUI(
        unique_Sites,
        property_list,
        controller_list_path,
        login_workbook_path,
        initial_user_list,
        root=picker_root,
    )
    gui.root.deiconify()
    gui.root.mainloop()
    