from selenium.common.exceptions import StaleElementReferenceException
from selenium.webdriver.support.ui import WebDriverWait


def _matching_visible_links(driver, label, menu_only, content_only):
    expected = " ".join(label.split()).casefold()
    if menu_only:
        selector = ".sideMenu a"
    elif content_only:
        selector = "#mainContent a, #maindata a"
    else:
        selector = "a"
    matches = []
    for link in driver.find_elements("css selector", selector):
        actual = " ".join((link.text or "").split()).casefold()
        if (
            actual == expected
            and link.is_displayed()
            and link.is_enabled()
        ):
            matches.append(link)
    return matches


def click_visible_link(
    driver, label, timeout, menu_only=False, content_only=False
):
    def unique_link(current_driver):
        matches = _matching_visible_links(
            current_driver, label, menu_only, content_only
        )
        return matches[0] if len(matches) == 1 else False

    link = WebDriverWait(
        driver,
        timeout,
        ignored_exceptions=(StaleElementReferenceException,),
    ).until(unique_link)
    link.click()
    return link


def wait_for_page_change(driver, previous_url, previous_source, timeout):
    return WebDriverWait(
        driver,
        timeout,
        ignored_exceptions=(StaleElementReferenceException,),
    ).until(
        lambda current_driver: (
            current_driver.current_url != previous_url
            or current_driver.page_source != previous_source
        )
    )


def has_visible_menu_links(driver):
    return any(
        link.is_displayed() and link.is_enabled()
        for link in driver.find_elements("css selector", ".sideMenu a")
    )
