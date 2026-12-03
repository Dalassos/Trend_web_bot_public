def find_value_cell(soup, target_text):
    for name_cell in soup.find_all("td", class_="pName"):
        if name_cell.get_text(strip=True) != target_text:
            continue

        value_cell = name_cell.find_next_sibling("td")
        if value_cell and "pName" not in (value_cell.get("class") or []):
            return value_cell

    return None
