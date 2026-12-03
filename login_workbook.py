from openpyxl import load_workbook


def load_login_users(path):
    workbook = load_workbook(path, read_only=True, data_only=True)
    try:
        worksheet = workbook.worksheets[0]
        headers = {
            str(cell.value).strip().lower(): cell.column - 1
            for cell in worksheet[1]
            if cell.value is not None
        }
        missing_headers = {"user", "password", "pin"} - headers.keys()
        if missing_headers:
            raise ValueError(
                f"Login workbook is missing required columns: {', '.join(sorted(missing_headers))}"
            )

        users = []
        for row in worksheet.iter_rows(min_row=2):
            user = [row[headers[column]].value for column in ("user", "password", "pin")]
            if any(value is not None for value in user):
                users.append(user)
        return users
    finally:
        workbook.close()
