import re

from openpyxl import Workbook


def create_scan_workbook(pages):
    if not pages:
        raise ValueError("At least one scan page is required.")

    workbook = Workbook()
    workbook.active.title = "__scan_placeholder__"
    return workbook


def write_scan_properties(workbook, page, controller, properties, row_index):
    if row_index < 2:
        raise ValueError("Scan result rows must be below the header row.")

    if page not in workbook.sheetnames:
        workbook.create_sheet(page)

    values = {
        "site": controller.site,
        "Lan": controller.lan,
        "OS": controller.os,
        "IP": controller.ip,
    }
    values.update(properties)
    sheet = workbook[page]

    for name, value in values.items():
        column = next(
            (cell.column for cell in sheet[1] if cell.value == name),
            None,
        )
        if column is None:
            column = next(
                (cell.column for cell in sheet[1] if cell.value is None),
                sheet.max_column + 1,
            )
            sheet.cell(row=1, column=column).value = name
        sheet.cell(row=row_index, column=column).value = value


def record_scan_failure(workbook, pages, controller, row_index, reason):
    if row_index < 2:
        raise ValueError("Scan result rows must be below the header row.")

    values = {
        "site": controller.site,
        "Lan": controller.lan,
        "OS": controller.os,
        "IP": controller.ip,
        "Scan Status": f"Failed: {reason}",
    }

    for page in pages:
        if page not in workbook.sheetnames:
            workbook.create_sheet(page)

        sheet = workbook[page]
        for header, value in values.items():
            column = next(
                (
                    cell.column
                    for cell in sheet[1]
                    if cell.value == header
                ),
                None,
            )
            if column is None:
                column = next(
                    (cell.column for cell in sheet[1] if cell.value is None),
                    sheet.max_column + 1,
                )
                sheet.cell(row=1, column=column).value = header
            sheet.cell(row=row_index, column=column).value = value


def record_scan_status(workbook, pages, row_index, status, controller=None):
    if row_index < 2:
        raise ValueError("Scan result rows must be below the header row.")

    values = {}
    if controller is not None:
        values.update(
            {
                "site": controller.site,
                "Lan": controller.lan,
                "OS": controller.os,
                "IP": controller.ip,
            }
        )
    values["Scan Status"] = status

    for page in pages:
        if page not in workbook.sheetnames:
            workbook.create_sheet(page)

        sheet = workbook[page]
        for header, value in values.items():
            column = next(
                (cell.column for cell in sheet[1] if cell.value == header),
                None,
            )
            if column is None:
                column = next(
                    (cell.column for cell in sheet[1] if cell.value is None),
                    sheet.max_column + 1,
                )
                sheet.cell(row=1, column=column).value = header
            sheet.cell(row=row_index, column=column).value = value


def record_missing_subproperty_rows(workbook, pages, controllers_by_row):
    for sheet_name in list(workbook.sheetnames):
        parents = [
            page
            for page in pages
            if sheet_name.startswith(f"{page}_")
        ]
        if not parents:
            continue

        parent = max(parents, key=len)
        parent_sheet = workbook[parent] if parent in workbook.sheetnames else None
        for row_index, controller in controllers_by_row.items():
            sheet = workbook[sheet_name]
            if any(cell.value is not None for cell in sheet[row_index]):
                continue

            parent_status = None
            if parent_sheet is not None:
                status_column = next(
                    (
                        cell.column
                        for cell in parent_sheet[1]
                        if cell.value == "Scan Status"
                    ),
                    None,
                )
                if status_column is not None:
                    parent_status = parent_sheet.cell(
                        row=row_index,
                        column=status_column,
                    ).value

            if isinstance(parent_status, str) and parent_status.startswith("Failed:"):
                status = (
                    "Not scanned because the parent property failed: "
                    + parent_status[len("Failed:"):].strip()
                )
            else:
                status = "Subproperty not present on controller"
            record_scan_status(
                workbook,
                [sheet_name],
                row_index,
                status,
                controller,
            )


def remove_empty_scan_placeholder(workbook):
    placeholder_name = "__scan_placeholder__"
    if placeholder_name not in workbook.sheetnames:
        return

    if len(workbook.sheetnames) > 1:
        workbook.remove(workbook[placeholder_name])
        return

    placeholder = workbook[placeholder_name]
    placeholder.title = "No Results"
    placeholder["A1"] = "No scan results were produced."


def page_scan_outcome(failures):
    if not failures:
        return True, None
    return False, "; ".join(reason for _, reason in failures)


def order_scan_sheets(workbook, pages):
    page_order = {page: index for index, page in enumerate(pages)}
    original_order = {
        name: index for index, name in enumerate(workbook.sheetnames)
    }

    def sheet_key(name):
        matching_pages = [
            page
            for page in pages
            if name == page or name.startswith(f"{page}_")
        ]
        if not matching_pages:
            return 0, original_order[name], 0, ()

        page = max(matching_pages, key=len)
        suffix = name[len(page):]
        natural_suffix = tuple(
            int(part) if part.isdigit() else part.casefold()
            for part in re.split(r"(\d+)", suffix)
        )
        return (
            1,
            page_order[page],
            0 if not suffix else 1,
            natural_suffix,
        )

    ordered_names = sorted(workbook.sheetnames, key=sheet_key)
    for target_index, name in enumerate(ordered_names):
        current_index = workbook.sheetnames.index(name)
        if current_index != target_index:
            workbook.move_sheet(
                workbook[name],
                offset=target_index - current_index,
            )


def retry_failed_controllers(workbook, pages, failures, retry_scan):
    results = []
    for controller, row_index, initial_reason in failures:
        pages_with_results = [
            page for page in pages if page in workbook.sheetnames
        ]
        try:
            success, reason = retry_scan(controller, row_index, initial_reason)
        except Exception as error:
            success = False
            reason = f"Retry error: {error}"

        if success:
            record_scan_status(
                workbook,
                pages_with_results,
                row_index,
                "Recovered on retry",
            )
        elif pages_with_results:
            record_scan_failure(
                workbook,
                pages_with_results,
                controller,
                row_index,
                reason,
            )
        elif not any(
            sheet_name.startswith(f"{page}_")
            for sheet_name in workbook.sheetnames
            for page in pages
        ):
            record_scan_failure(
                workbook,
                pages,
                controller,
                row_index,
                reason,
            )

        results.append(
            (controller, row_index, initial_reason, success, reason)
        )

    return results
