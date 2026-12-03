from bs4 import BeautifulSoup


def find_value_cell(soup, target_text):
    for name_cell in soup.find_all("td", class_="pName"):
        if name_cell.get_text(strip=True) != target_text:
            continue

        value_cell = name_cell.find_next_sibling("td")
        if value_cell and "pName" not in (value_cell.get("class") or []):
            return value_cell

    return None


def is_login_page(html):
    soup = BeautifulSoup(html, "html.parser")
    for form in soup.find_all("form"):
        inputs = form.find_all("input")
        input_names = {
            str(field.get("name", "")).lower()
            for field in inputs
        } | {
            str(field.get("id", "")).lower()
            for field in inputs
        }
        has_username = any(
            "user" in name or "login" in name
            for name in input_names
        )
        has_password = any(
            str(field.get("type", "")).lower() == "password"
            for field in inputs
        )
        submit = form.find("input", attrs={"type": "submit"})
        has_login_submit = (
            submit is not None
            and "login" in str(submit.get("value", "")).lower()
        )
        if has_username and has_password and has_login_submit:
            return True
    return False


def page_response_error(html):
    content = html.lower()
    if any(
        marker in content
        for marker in (
            "error 401",
            "401 unauthorized",
            "http 401",
            "http error 401",
        )
    ):
        return (
            "HTTP 401 Unauthorized for this page; the session may be expired "
            "or this account may lack access."
        )
    if "403 forbidden" in content or "error 403" in content:
        if is_login_page(html):
            return (
                "HTTP 403 Forbidden with the controller's login form displayed; "
                "the session was not retained."
            )
        return "HTTP 403 Forbidden: the controller denied access to this page."
    if "error 404" in content or "404 not found" in content:
        return "HTTP 404 Not Found: this page route is unavailable on the controller."
    if "session expired" in content:
        return "The controller reports that the session has expired."
    return None
