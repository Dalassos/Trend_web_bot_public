from selenium.common.exceptions import StaleElementReferenceException
from selenium.webdriver.support.ui import WebDriverWait


_USERNAME_TOKENS = ("user", "login", "email", "account")
_SUBMIT_LABELS = ("login", "log in", "sign in", "submit")


def _forms(driver):
    forms = driver.find_elements("tag name", "form")
    return forms or [driver]


def _visible_enabled(elements):
    return [
        element
        for element in elements
        if element.is_displayed() and element.is_enabled()
    ]


def _field_type(element):
    return (element.get_attribute("type") or "text").strip().lower()


def _username_fields(inputs):
    return [
        element
        for element in inputs
        if _field_type(element) in ("text", "email", "tel")
    ]


def _field_metadata(field):
    return " ".join(
        field.get_attribute(attribute) or ""
        for attribute in ("id", "name", "autocomplete")
    ).lower()


def login_form_present(driver):
    for form in _forms(driver):
        inputs = _visible_enabled(form.find_elements("css selector", "input"))
        if any(_field_type(element) == "password" for element in inputs):
            if _username_fields(inputs):
                return True
    return False


def wait_for_login_form_to_disappear(driver, timeout):
    return WebDriverWait(
        driver,
        timeout,
        ignored_exceptions=(StaleElementReferenceException,),
    ).until(lambda current_driver: not login_form_present(current_driver))


def _choose_username_field(fields):
    named = [
        field
        for field in fields
        if any(token in _field_metadata(field) for token in _USERNAME_TOKENS)
    ]
    if len(named) == 1:
        return named[0]
    if len(named) > 1:
        return None
    without_pin = [
        field for field in fields if "pin" not in _field_metadata(field)
    ]
    if len(without_pin) == 1:
        return without_pin[0]
    return None


def _choose_password_field(fields):
    preferred = [
        field
        for field in fields
        if (field.get_attribute("autocomplete") or "").lower()
        == "current-password"
    ]
    if len(preferred) == 1:
        return preferred[0]
    if len(fields) == 1:
        return fields[0]
    return None


def _submit_controls(form, inputs):
    controls = inputs + _visible_enabled(
        form.find_elements("css selector", "button")
    )
    return [
        control
        for control in controls
        if (
            control.tag_name.lower() == "input"
            and _field_type(control) in ("submit", "image", "button")
        )
        or (
            control.tag_name.lower() == "button"
            and (control.get_attribute("type") or "submit").lower()
            in ("submit", "button")
        )
    ]


def _choose_submit_control(controls):
    preferred = []
    for control in controls:
        label = " ".join(
            (
                control.get_attribute("value") or "",
                control.text or "",
            )
        ).strip().lower()
        if any(marker in label for marker in _SUBMIT_LABELS):
            preferred.append(control)
    if len(preferred) == 1:
        return preferred[0]
    if len(controls) == 1:
        return controls[0]
    return None


def fill_and_submit_login_form(driver, username, password, pin=None):
    forms = driver.find_elements("tag name", "form")
    form_scopes = forms or [driver]
    visible_text_count = 0
    visible_password_count = 0
    for form in form_scopes:
        inputs = _visible_enabled(form.find_elements("css selector", "input"))
        password_fields = [
            field for field in inputs if _field_type(field) == "password"
        ]
        username_fields = _username_fields(inputs)
        visible_text_count += len(username_fields)
        visible_password_count += len(password_fields)
        if not password_fields:
            continue

        username_field = _choose_username_field(username_fields)
        password_field = _choose_password_field(password_fields)
        if username_field is None:
            return False, (
                f"Login form has {len(username_fields)} visible username fields; "
                "cannot select one safely."
            )
        if password_field is None:
            return False, (
                f"Login form has {len(password_fields)} visible password fields; "
                "cannot select one safely."
            )

        pin_fields = [
            field
            for field in username_fields
            if field is not username_field
            if "pin" in _field_metadata(field)
        ]
        if pin not in (None, "") and len(pin_fields) > 1:
            return False, (
                f"Login form has {len(pin_fields)} possible PIN fields; "
                "cannot select one safely."
            )

        submit_controls = _submit_controls(form, inputs)
        submit_control = _choose_submit_control(submit_controls)
        if submit_control is None:
            return False, (
                f"Login form has {len(submit_controls)} possible submit controls; "
                "cannot select one safely."
            )

        username_field.clear()
        username_field.send_keys(username)
        password_field.clear()
        password_field.send_keys(password)
        if pin not in (None, "") and pin_fields:
            pin_fields[0].clear()
            pin_fields[0].send_keys(pin)
        if username_field.get_attribute("value") != username:
            return False, "Username field did not retain the entered value."
        if password_field.get_attribute("value") != password:
            return False, "Password field did not retain the entered value."
        if pin not in (None, "") and pin_fields:
            if pin_fields[0].get_attribute("value") != pin:
                return False, "PIN field did not retain the entered value."

        submit_control.click()
        return True, (
            "Located and verified one username field, one password field, "
            f"and one submit control; workbook PIN supplied: "
            f"{pin not in (None, '')}; named PIN field detected: "
            f"{bool(pin_fields)}; "
            "submitted without logging credential values."
        )

    return False, (
        "No visible login form with usable username/password fields was found "
        f"(forms={len(forms)}, visible username fields={visible_text_count}, "
        f"visible password fields={visible_password_count})."
    )
