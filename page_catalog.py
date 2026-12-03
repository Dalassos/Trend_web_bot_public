from urllib.parse import urlsplit

from bs4 import BeautifulSoup


def has_modules_menu(html):
    return BeautifulSoup(html, "html.parser").find(class_="sideMenu") is not None


def extract_page_names(html):
    soup = BeautifulSoup(html, "html.parser")
    menu = soup.find(class_="sideMenu")
    if menu is None:
        raise ValueError("The controller Modules menu was not found.")

    pages = []
    for link in menu.find_all("a"):
        name = " ".join(link.get_text(" ", strip=True).split())
        href = link.get("href", "").strip()
        if not name or not href:
            continue
        parsed_href = urlsplit(href)
        if (
            href.startswith("#")
            or parsed_href.scheme
            or parsed_href.netloc
        ):
            continue
        if name not in pages:
            pages.append(name)
    return pages


def merge_page_names(configured_pages, discovered_pages):
    pages = []
    for name in list(configured_pages) + list(discovered_pages):
        if name not in pages:
            pages.append(name)
    return pages
