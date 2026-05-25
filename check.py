from tkinter import Tk, filedialog
from openpyxl import load_workbook

def validate_excel(file_path):
    workbook = load_workbook(file_path, data_only=True)
    sheet = workbook.active

    errors = []
    headers = {}

    for col in range(1, sheet.max_column + 1):
        header_value = sheet.cell(row=1, column=col).value

        if header_value is not None:
            language = str(header_value).strip()

            if language != "":
                headers[col] = language

    for row in range(2, sheet.max_row + 1):

        entire_row_empty = True

        for col in headers.keys():
            value = sheet.cell(row=row, column=col).value

            if value is not None and str(value).strip() != "":
                entire_row_empty = False
                break

        if entire_row_empty:
            continue

        for col, language in headers.items():

            value = sheet.cell(row=row, column=col).value

            if value is None or str(value).strip() == "":
                column_letter = sheet.cell(row=1, column=col).column_letter

                errors.append(
                    f"Missing value -> Language: '{language}', "
                    f"Cell: {column_letter}{row}"
                )

    workbook.close()

    if errors:
        print("\nVALIDATION FAILED\n")
        print("=" * 60)

        for error in errors:
            print(error)

        print("\nTotal Errors:", len(errors))

    else:
        print("\nVALIDATION SUCCESSFUL")
        print("No empty translation cells found.")


def select_file():
    root = Tk()
    root.withdraw()


    root.attributes('-topmost', True)

    file_path = filedialog.askopenfilename(
        parent=root,
        title="Select Excel File",
        filetypes=[("Excel Files", "*.xlsx *.xls")]
    )

    if file_path:
        print(f"\nSelected File:\n{file_path}")
        validate_excel(file_path)
    else:
        print("No file selected.")


if __name__ == "__main__":
    select_file()