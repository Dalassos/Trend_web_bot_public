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


def record_scan_status(workbook, pages, row_index, status):
    if row_index < 2:
        raise ValueError("Scan result rows must be below the header row.")

    for page in pages:
        if page not in workbook.sheetnames:
            workbook.create_sheet(page)

        sheet = workbook[page]
        column = next(
            (cell.column for cell in sheet[1] if cell.value == "Scan Status"),
            None,
        )
        if column is None:
            column = next(
                (cell.column for cell in sheet[1] if cell.value is None),
                sheet.max_column + 1,
            )
            sheet.cell(row=1, column=column).value = "Scan Status"
        sheet.cell(row=row_index, column=column).value = status


def retry_failed_controllers(workbook, pages, failures, retry_scan):
    results = []
    for controller, row_index, initial_reason in failures:
        try:
            success, reason = retry_scan(controller, row_index, initial_reason)
        except Exception as error:
            success = False
            reason = f"Retry error: {error}"

        if success:
            record_scan_status(
                workbook,
                pages,
                row_index,
                "Recovered on retry",
            )
        else:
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
