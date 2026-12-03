from urllib.parse import urlsplit

from bs4 import BeautifulSoup


def extract_page_links(html):
    soup = BeautifulSoup(html, "html.parser")
    menu = soup.find(class_="sideMenu")
    if menu is None:
        raise ValueError("The controller Modules menu was not found.")

    pages = {}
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
        pages[name] = href
    return pages


def merge_page_links(configured_pages, discovered_pages):
    return {**configured_pages, **discovered_pages}
