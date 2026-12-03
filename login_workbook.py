from io import BytesIO

import msoffcrypto
from msoffcrypto.exceptions import InvalidKeyError
from openpyxl import load_workbook


_REQUIRED_HEADERS = {"user", "password", "pin"}


def is_encrypted_workbook(path):
    with open(path, "rb") as source:
        return msoffcrypto.OfficeFile(source).is_encrypted()


def load_login_users(path, password=None):
    decrypted = None
    workbook = None
    try:
        with open(path, "rb") as source:
            office_file = msoffcrypto.OfficeFile(source)
            if office_file.is_encrypted():
                if password is None:
                    raise ValueError("The login workbook is encrypted and requires its password.")
                try:
                    office_file.load_key(password=password, verify_password=True)
                    decrypted = BytesIO()
                    office_file.decrypt(decrypted, verify_integrity=True)
                except InvalidKeyError as error:
                    raise ValueError(
                        "The password is incorrect; check it and try again."
                    ) from error
                decrypted.seek(0)
                workbook = load_workbook(decrypted, read_only=True, data_only=True)
            else:
                workbook = load_workbook(path, read_only=True, data_only=True)

        candidates = []
        for worksheet in workbook.worksheets:
            header_row = next(
                worksheet.iter_rows(min_row=1, max_row=1),
                (),
            )
            headers = {
                str(cell.value).strip().lower(): cell.column - 1
                for cell in header_row
                if cell.value is not None
            }
            if _REQUIRED_HEADERS.issubset(headers):
                candidates.append((worksheet, headers))

        if not candidates:
            required = ", ".join(sorted(_REQUIRED_HEADERS))
            raise ValueError(
                f"No worksheet contains the required login columns: {required}."
            )
        if len(candidates) > 1:
            names = ", ".join(worksheet.title for worksheet, _ in candidates)
            raise ValueError(
                f"Multiple worksheets contain login columns ({names}); "
                "the workbook must have only one."
            )

        worksheet, headers = candidates[0]
        users = []
        for row in worksheet.iter_rows(min_row=2):
            user = [
                row[headers[column]].value
                if headers[column] < len(row)
                else None
                for column in ("user", "password", "pin")
            ]
            if any(value is not None for value in user):
                users.append(user)
        return users
    finally:
        if workbook is not None:
            workbook.close()
        if decrypted is not None:
            decrypted.close()
