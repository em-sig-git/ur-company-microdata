
import csv
from io import BytesIO
from pathlib import Path

import requests
from openpyxl import load_workbook


SOURCE_URL = "https://e.csp.gov.lv/mansuzn/Home/IzdrukatSarakstu"

REPO_ROOT = Path(__file__).resolve().parent.parent
DATA_DIR = REPO_ROOT / "data"

CSV_OUTPUT_PATH = DATA_DIR / "csp_nace_reset.csv"

DOWNLOAD_TIMEOUT_SECONDS = 120


def download_xlsx(url: str) -> bytes:
    headers = {
        "User-Agent": "Mozilla/5.0",
        "Accept": (
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet,"
            "application/vnd.ms-excel,"
            "*/*"
        ),
    }

    response = requests.get(
        url,
        headers=headers,
        timeout=DOWNLOAD_TIMEOUT_SECONDS,
        allow_redirects=True,
    )
    response.raise_for_status()

    content = response.content

    if not content.startswith(b"PK"):
        preview = content[:1000].decode("utf-8", errors="replace")
        raise ValueError(
            "The endpoint did not return an XLSX file. "
            f"Response preview:\n{preview}"
        )

    return content


def reset_dimensions_if_supported(worksheet) -> None:
    if hasattr(worksheet, "reset_dimensions"):
        worksheet.reset_dimensions()


def clean_csv_value(value):
    if value is None:
        return ""

    return value


def xlsx_to_csv_with_reset_dimensions(
    source_content: bytes,
    output_path: Path,
) -> None:
    workbook = load_workbook(
        BytesIO(source_content),
        read_only=True,
        data_only=True,
    )

    try:
        if not workbook.worksheets:
            raise ValueError("Downloaded XLSX contains no worksheets.")

        worksheet = workbook.worksheets[0]
        reset_dimensions_if_supported(worksheet)

        output_path.parent.mkdir(parents=True, exist_ok=True)

        with output_path.open(
            mode="w",
            newline="",
            encoding="utf-8-sig",
        ) as f:
            writer = csv.writer(f, delimiter=",", quoting=csv.QUOTE_MINIMAL)

            rows_written = 0

            for row in worksheet.iter_rows(values_only=True):
                writer.writerow([clean_csv_value(value) for value in row])
                rows_written += 1

        if rows_written == 0:
            raise ValueError("Downloaded XLSX was opened, but no rows were written.")

    finally:
        workbook.close()


def main() -> None:
    DATA_DIR.mkdir(parents=True, exist_ok=True)

    content = download_xlsx(SOURCE_URL)

    xlsx_to_csv_with_reset_dimensions(
        source_content=content,
        output_path=CSV_OUTPUT_PATH,
    )

    print(f"CSV saved to: {CSV_OUTPUT_PATH}")


if __name__ == "__main__":
    main()