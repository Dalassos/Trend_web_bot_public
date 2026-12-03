import difflib
import json
import os
import re

import pandas as pd


CONTROLLER_COLUMNS = {
    "siteLabel": (
        "site name",
        "site label",
        "site",
        "location",
        "building",
    ),
    "LanNo": (
        "lan number",
        "lan no",
        "lan",
    ),
    "NodeAddress": (
        "node address",
        "outstation address",
        "controller number",
        "controller address",
        "os number",
        "os",
    ),
    "nodeIpAddr": (
        "node ip address",
        "node ip addr",
        "controller ip address",
        "controller ip",
        "ip address",
        "ip addr",
        "ip adr",
        "ipv4",
        "ipv4 address",
        "ip",
    ),
}


def _normalize_header(value):
    return re.sub(r"[^a-z0-9]", "", str(value).lower())


def detect_controller_columns(columns):
    """Return canonical field names mapped to their best matching column indexes."""
    normalized = [_normalize_header(column) for column in columns]
    candidates = []

    for field, aliases in CONTROLLER_COLUMNS.items():
        normalized_aliases = [_normalize_header(alias) for alias in aliases]
        for index, header in enumerate(normalized):
            header_tokens = set(re.findall(r"[a-z0-9]+", str(columns[index]).lower()))
            scores = []
            for alias in normalized_aliases:
                if field == "nodeIpAddr" and alias.startswith(("ip", "ipv4")):
                    if not header_tokens.intersection({"ip", "ipv4"}):
                        continue
                if header == alias:
                    scores.append(1.0)
                elif len(alias) >= 4 and alias in header:
                    scores.append(0.9)
                elif len(alias) >= 4:
                    scores.append(difflib.SequenceMatcher(None, header, alias).ratio())
            score = max(scores, default=0.0)
            if score >= 0.82:
                candidates.append((score, field, index))

    result = {}
    used_indexes = set()
    for score, field, index in sorted(candidates, reverse=True):
        if field not in result and index not in used_indexes:
            result[field] = index
            used_indexes.add(index)
    return result


def load_controller_list(path, preferred_sheet):
    """Load a CSV or Excel controller list and expose normalized controller fields."""
    extension = os.path.splitext(os.fspath(path))[1].lower()
    if extension == ".csv":
        source = pd.read_csv(path, encoding="utf-8-sig", sep=None, engine="python")
        mapping = detect_controller_columns(source.columns)
        return _normalize_controller_data(source, mapping), "CSV", mapping

    if extension not in {".xlsx", ".xlsm"}:
        raise ValueError("Controller lists must be CSV or Excel (.xlsx/.xlsm) files.")

    with pd.ExcelFile(path, engine="openpyxl") as workbook:
        best_sheet = None
        best_mapping = {}

        sheet_order = list(workbook.sheet_names)
        if preferred_sheet in sheet_order:
            sheet_order.remove(preferred_sheet)
            sheet_order.insert(0, preferred_sheet)

        for sheet_name in sheet_order:
            headers = pd.read_excel(workbook, sheet_name=sheet_name, nrows=0)
            mapping = detect_controller_columns(headers.columns)
            if len(mapping) > len(best_mapping):
                best_sheet = sheet_name
                best_mapping = mapping

        if best_sheet is None:
            raise ValueError("The Excel workbook does not contain any worksheets.")

        source = pd.read_excel(workbook, sheet_name=best_sheet)

    return _normalize_controller_data(source, best_mapping), best_sheet, best_mapping


def _normalize_controller_data(source, mapping):
    normalized = pd.DataFrame(index=source.index)
    for field in CONTROLLER_COLUMNS:
        if field in mapping:
            normalized[field] = source.iloc[:, mapping[field]]
        else:
            normalized[field] = None

    return normalized


def _settings_path():
    settings_root = os.environ.get("LOCALAPPDATA", os.path.expanduser("~"))
    return os.path.join(settings_root, "TrendWebInterfaceBot", "settings.json")


def _load_settings(settings_file):
    if not os.path.exists(settings_file):
        return {}
    with open(settings_file, "r", encoding="utf-8") as settings:
        saved = json.load(settings)
    if not isinstance(saved, dict):
        raise ValueError("Saved settings must be a JSON object.")
    return saved


def _save_settings(saved, settings_file):
    settings_directory = os.path.dirname(settings_file)
    if settings_directory:
        os.makedirs(settings_directory, exist_ok=True)
    with open(settings_file, "w", encoding="utf-8") as settings:
        json.dump(saved, settings, indent=2)


def load_saved_controller_path(settings_file=None):
    settings_file = settings_file or _settings_path()
    saved = _load_settings(settings_file)
    path = saved.get("controller_list_path")
    if path is not None and not isinstance(path, str):
        raise ValueError("Saved controller-list path must be a string.")
    return path


def save_controller_path(path, settings_file=None):
    settings_file = settings_file or _settings_path()
    saved = _load_settings(settings_file)
    saved["controller_list_path"] = os.path.abspath(path)
    _save_settings(saved, settings_file)


def load_saved_login_path(settings_file=None):
    settings_file = settings_file or _settings_path()
    saved = _load_settings(settings_file)
    path = saved.get("login_workbook_path")
    if path is not None and not isinstance(path, str):
        raise ValueError("Saved login-workbook path must be a string.")
    return path


def save_login_path(path, settings_file=None):
    settings_file = settings_file or _settings_path()
    saved = _load_settings(settings_file)
    saved["login_workbook_path"] = os.path.abspath(path)
    _save_settings(saved, settings_file)


def load_saved_selections(settings_file=None):
    settings_file = settings_file or _settings_path()
    saved = _load_settings(settings_file)
    selections = saved.get("selections", {})
    if not isinstance(selections, dict):
        raise ValueError("Saved selections must be a JSON object.")

    result = {}
    for key in ("sites", "properties"):
        values = selections.get(key, [])
        if not isinstance(values, list) or any(not isinstance(value, str) for value in values):
            raise ValueError(f"Saved {key} selection must be a list of strings.")
        result[key] = values
    return result


def save_selections(sites, properties, settings_file=None):
    for key, values in (("sites", sites), ("properties", properties)):
        if not isinstance(values, (list, tuple)) or any(
            not isinstance(value, str) for value in values
        ):
            raise ValueError(f"{key.capitalize()} selection must be a list of strings.")

    settings_file = settings_file or _settings_path()
    saved = _load_settings(settings_file)
    saved["selections"] = {
        "sites": list(sites),
        "properties": list(properties),
    }
    _save_settings(saved, settings_file)


def load_saved_discovered_pages(settings_file=None):
    settings_file = settings_file or _settings_path()
    saved = _load_settings(settings_file)
    pages = saved.get("discovered_pages", [])
    if isinstance(pages, dict):
        if any(not isinstance(name, str) for name in pages):
            raise ValueError("Saved discovered page names must be strings.")
        pages = list(pages)
        saved["discovered_pages"] = pages
        _save_settings(saved, settings_file)
    if not isinstance(pages, list) or any(
        not isinstance(name, str) for name in pages
    ):
        raise ValueError("Saved discovered pages must be a list of names.")
    return pages


def save_discovered_pages(pages, settings_file=None):
    if not isinstance(pages, (list, tuple)) or any(
        not isinstance(name, str) for name in pages
    ):
        raise ValueError("Discovered pages must be a list of names.")

    settings_file = settings_file or _settings_path()
    saved = _load_settings(settings_file)
    saved["discovered_pages"] = list(dict.fromkeys(pages))
    _save_settings(saved, settings_file)


def find_unavailable_selections(sites, properties, available_sites, available_properties):
    available_sites = set(available_sites)
    available_properties = set(available_properties)
    return {
        "sites": [site for site in sites if site not in available_sites],
        "properties": [
            prop for prop in properties if prop not in available_properties
        ],
    }
