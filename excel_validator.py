
import csv
import sys
from pathlib import Path
from openpyxl import load_workbook


def validate_excel(file_path):
    path = Path(file_path)

    # Check whether the file exists
    if not path.exists():
        print(f"File not found: {path}")
        return

    # Check file extension
    if path.suffix.lower() not in [".xlsx", ".xlsm"]:
        print("Please provide an .xlsx or .xlsm file.")
        return

    try:
        workbook = load_workbook(path, data_only=True)
        sheet = workbook.active

        issues = []
        seen_rows = set()

        for row_number, row in enumerate(
            sheet.iter_rows(values_only=True), start=1
        ):
            values = tuple(row)

            # Skip completely empty rows
            if all(value is None for value in values):
                continue

            # Check empty cells
            for column_number, value in enumerate(values, start=1):
                if value is None or str(value).strip() == "":
                    issues.append([
                        "EMPTY_CELL",
                        row_number,
                        column_number,
                        "Empty cell found"
                    ])

            # Check duplicate rows
            if values in seen_rows:
                issues.append([
                    "DUPLICATE_ROW",
                    row_number,
                    "",
                    "Duplicate row found"
                ])
            else:
                seen_rows.add(values)

        # Create CSV report
        report_path = path.with_name(
            path.stem + "_validation_report.csv"
        )

        with open(
            report_path,
            "w",
            newline="",
            encoding="utf-8-sig"
        ) as report:
            writer = csv.writer(report)
            writer.writerow([
                "Issue Type",
                "Row",
                "Column",
                "Description"
            ])
            writer.writerows(issues)

        print(f"Validation completed: {path.name}")
        print(f"Total issues: {len(issues)}")
        print(f"Report saved: {report_path}")

        workbook.close()

    except Exception as error:
        print(f"Error processing file: {error}")


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("Usage: python excel_validator.py your_file.xlsx")
    else:
        validate_excel(sys.argv[1])
