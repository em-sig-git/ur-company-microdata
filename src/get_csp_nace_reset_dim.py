#!/usr/bin/env python3

from pathlib import Path
from tempfile import NamedTemporaryFile
from io import BytesIO

import requests
from openpyxl import load_workbook, Workbook


SOURCE_URL = "https://e.csp.gov.lv/mansuzn/Home/IzdrukatSarakstu"


REPO_ROOT = Path(__file__).resolve().parent.parent
DATA_DIR = REPO_ROOT / "data"

RESET_OUTPUT_PATH = DATA_DIR / "csp_nace_reset.xlsx"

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


def rebuild_xlsx_with_reset_dimensions(source_content: bytes, output_path: Path) -> None:
    source_wb = load_workbook(
        BytesIO(source_content),
        read_only=True,
        data_only=True,
    )

    target_wb = Workbook(write_only=True)

    try:
        if target_wb.worksheets:
            target_wb.remove(target_wb.worksheets[0])

        for source_ws in source_wb.worksheets:
            reset_dimensions_if_supported(source_ws)

            target_ws = target_wb.create_sheet(title=source_ws.title)

            for row in source_ws.iter_rows(values_only=True):
                target_ws.append(row)

        output_path.parent.mkdir(parents=True, exist_ok=True)
        target_wb.save(output_path)

    finally:
        source_wb.close()
        target_wb.close()


def main() -> None:
    DATA_DIR.mkdir(parents=True, exist_ok=True)

    content = download_xlsx(SOURCE_URL)

    rebuild_xlsx_with_reset_dimensions(content, RESET_OUTPUT_PATH)

    print(f"Clean XLSX saved to: {RESET_OUTPUT_PATH}")


if __name__ == "__main__":
    main()