from __future__ import annotations

import json
import re
import sys
from pathlib import Path
from types import SimpleNamespace
from typing import Any

import openpyxl
import pymupdf
import zxingcpp
from PIL import Image, ImageEnhance, ImageFilter, ImageOps
from pypdf import PdfReader, PdfWriter

scan_config = SimpleNamespace(
    **json.loads(
        Path(__file__).with_name("scan_config.json").read_text(encoding="utf-8")
    )
)


INVALID_FILENAME_CHARS = re.compile(r'[<>:"/\\|?*\x00-\x1f]')
WINDOWS_RESERVED_NAMES = {
    "CON",
    "PRN",
    "AUX",
    "NUL",
    *(f"COM{number}" for number in range(1, 10)),
    *(f"LPT{number}" for number in range(1, 10)),
}
QR_NAME_PATTERN = re.compile(r'"[^"\r\n]*name"\s*:\s*"([^"\r\n]+)"', re.IGNORECASE)


def select_source_pdf(work_dir: Path) -> Path:
    if scan_config.SOURCE_PDF:
        source = work_dir / scan_config.SOURCE_PDF
        if not source.is_file() or source.suffix.casefold() != ".pdf":
            raise FileNotFoundError(f"PDF not found in work date folder: {source}")
        return source

    pdfs = sorted(
        path
        for path in work_dir.glob("*.pdf")
        if path.is_file()
    )
    if not pdfs:
        raise FileNotFoundError(f"No PDF files found in work date folder: {work_dir}")
    if len(pdfs) > 1:
        names = "\n".join(f"  - {path.name}" for path in pdfs)
        raise ValueError(
            "More than one PDF was found. Set SOURCE_PDF in scan_config.json:\n"
            f"{names}"
        )
    return pdfs[0]


def decode_student_name(text: str) -> str:
    payload: Any
    try:
        payload = json.loads(text)
    except json.JSONDecodeError:
        payload = text

    if isinstance(payload, dict):
        name = next(
            (
                payload[key]
                for key in ("student_name", "name", "full_name")
                if isinstance(payload.get(key), str) and payload[key].strip()
            ),
            None,
        )
        if name is None:
            raise ValueError("QR code JSON does not contain a student name.")
    elif isinstance(payload, str):
        name = payload
    else:
        raise ValueError("QR code does not contain a student name.")

    name = " ".join(name.split())
    if not name:
        raise ValueError("QR code contains an empty student name.")
    return name


def safe_filename(name: str) -> str:
    sanitized = INVALID_FILENAME_CHARS.sub("_", name).strip().rstrip(". ")
    if not sanitized:
        raise ValueError("Student name cannot be used as a filename.")
    if sanitized.split(".", 1)[0].upper() in WINDOWS_RESERVED_NAMES:
        sanitized = f"_{sanitized}"
    return sanitized


def unique_output_path(output_dir: Path, base_name: str) -> Path:
    candidate = output_dir / f"{base_name}.pdf"
    suffix = 2
    while candidate.exists():
        candidate = output_dir / f"{base_name} ({suffix}).pdf"
        suffix += 1
    return candidate


def print_console(message: str, *, error: bool = False) -> None:
    stream = sys.stderr if error else sys.stdout
    encoding = stream.encoding or "utf-8"
    safe_message = message.encode(encoding, errors="backslashreplace").decode(encoding)
    print(safe_message, file=stream)


def load_class_roster(base_dir: Path, work_dir: Path) -> set[str]:
    workbook_path = (
        base_dir / scan_config.STUDENT_LIST_FILE
        if scan_config.STUDENT_LIST_FILE
        else work_dir.parent / f"{work_dir.parent.name}.xlsx"
    )
    if not workbook_path.is_file():
        raise FileNotFoundError(
            f"Student list was not found: {workbook_path}. "
            "Set STUDENT_LIST_FILE in scan_config.json."
        )

    workbook = openpyxl.load_workbook(workbook_path, read_only=True, data_only=True)
    try:
        selected_sheet = None
        student_column = None
        expected_header = scan_config.STUDENT_COLUMN_NAME.strip().casefold()
        for worksheet in workbook.worksheets:
            header = next(
                worksheet.iter_rows(min_row=1, max_row=1, values_only=True),
                (),
            )
            for column_index, value in enumerate(header):
                if isinstance(value, str) and value.strip().casefold() == expected_header:
                    selected_sheet = worksheet
                    student_column = column_index
                    break
            if selected_sheet is not None:
                break

        if selected_sheet is None or student_column is None:
            raise ValueError(
                f"Column {scan_config.STUDENT_COLUMN_NAME!r} was not found in the "
                f"first row of any sheet in {workbook_path.name!r}."
            )

        names = {
            " ".join(str(row[student_column]).split())
            for row in selected_sheet.iter_rows(min_row=2, values_only=True)
            if student_column < len(row)
            and row[student_column] is not None
            and str(row[student_column]).strip()
        }
        if not names:
            raise ValueError(
                f"No student names were found in column "
                f"{scan_config.STUDENT_COLUMN_NAME!r} in {workbook_path.name!r}."
            )
        return names
    finally:
        workbook.close()


def read_page_student_name(
    pdf_document: pymupdf.Document,
    page_number: int,
    roster_names: set[str] | None = None,
) -> str:
    page = pdf_document.load_page(page_number)
    dpi_values = [scan_config.QR_RENDER_DPI]
    if scan_config.QR_RETRY_DPI > scan_config.QR_RENDER_DPI:
        dpi_values.append(scan_config.QR_RETRY_DPI)

    for dpi in dpi_values:
        scale = dpi / 72
        pixmap = page.get_pixmap(
            matrix=pymupdf.Matrix(scale, scale),
            colorspace=pymupdf.csRGB,
            alpha=False,
        )
        image = Image.frombytes("RGB", (pixmap.width, pixmap.height), pixmap.samples)
        names = decode_names_from_image(image)

        if not names and dpi == dpi_values[-1]:
            grayscale = ImageOps.autocontrast(image.convert("L")).convert("RGB")
            enhanced = ImageEnhance.Contrast(grayscale).enhance(1.7).filter(
                ImageFilter.UnsharpMask(radius=2, percent=160, threshold=3)
            )
            names = decode_names_from_image(enhanced)

        if len(names) == 1:
            return names.pop()
        if len(names) > 1:
            raise ValueError("More than one different student QR code was found.")

    if roster_names:
        names = read_qr_from_expected_area(page, roster_names)
        if len(names) == 1:
            return names.pop()
        if len(names) > 1:
            raise ValueError(
                "The QR area contains multiple names from the class list; "
                "the student could not be determined safely."
            )

    raise ValueError("No readable student QR code was found.")


def read_qr_from_expected_area(
    page: pymupdf.Page,
    roster_names: set[str],
) -> set[str]:
    bounds = (
        scan_config.QR_AREA_LEFT,
        scan_config.QR_AREA_TOP,
        scan_config.QR_AREA_RIGHT,
        scan_config.QR_AREA_BOTTOM,
    )
    left, top, right, bottom = bounds
    if not (0 <= left < right <= 1 and 0 <= top < bottom <= 1):
        raise ValueError("QR area coordinates in scan_config.json must be within 0..1.")

    scale = scan_config.QR_RETRY_DPI / 72
    pixmap = page.get_pixmap(
        matrix=pymupdf.Matrix(scale, scale),
        colorspace=pymupdf.csRGB,
        alpha=False,
    )
    image = Image.frombytes("RGB", (pixmap.width, pixmap.height), pixmap.samples)
    crop = image.crop(
        (
            round(left * image.width),
            round(top * image.height),
            round(right * image.width),
            round(bottom * image.height),
        )
    )
    gray = ImageOps.autocontrast(crop.convert("L"))
    enhanced = ImageEnhance.Contrast(gray).enhance(1.7).filter(
        ImageFilter.UnsharpMask(radius=2, percent=160, threshold=3)
    )

    names: set[str] = set()
    for candidate_image in (crop, gray, enhanced):
        barcodes = zxingcpp.read_barcodes(
            candidate_image,
            formats=zxingcpp.BarcodeFormat.QRCode,
            return_errors=True,
        )
        for barcode in barcodes:
            if barcode.format != zxingcpp.BarcodeFormat.QRCode:
                continue
            decoded_texts = [barcode.text]
            raw_bytes = bytes(barcode.bytes)
            if raw_bytes:
                decoded_texts.append(raw_bytes.decode("utf-8", errors="replace"))
            for text in decoded_texts:
                for name in extract_qr_names(text):
                    if name in roster_names:
                        names.add(name)
    return names


def extract_qr_names(text: str) -> set[str]:
    names: set[str] = set()
    try:
        payload = json.loads(text)
    except json.JSONDecodeError:
        payload = None

    if isinstance(payload, dict):
        for key in ("student_name", "name", "full_name"):
            value = payload.get(key)
            if isinstance(value, str) and value.strip():
                names.add(" ".join(value.split()))

    for match in QR_NAME_PATTERN.finditer(text):
        names.add(" ".join(match.group(1).split()))
    return names


def decode_names_from_image(image: Image.Image) -> set[str]:
    barcodes = zxingcpp.read_barcodes(
        image,
        formats=zxingcpp.BarcodeFormat.QRCode,
    )
    names: set[str] = set()
    for barcode in barcodes:
        if barcode.text:
            try:
                names.add(decode_student_name(barcode.text))
            except ValueError:
                continue
    return names


def write_single_page(source_reader: PdfReader, page_number: int, output_path: Path) -> None:
    writer = PdfWriter()
    writer.add_page(source_reader.pages[page_number])
    with output_path.open("wb") as output_file:
        writer.write(output_file)


def split_pdf(
    source: Path,
    output_dir: Path,
    roster_names: set[str],
) -> tuple[int, int]:
    reader = PdfReader(str(source))
    with pymupdf.open(source) as pdf_document:
        if len(reader.pages) != pdf_document.page_count:
            raise ValueError("PDF page count differs between PDF readers.")

        output_dir.mkdir(parents=True, exist_ok=True)
        recognized = 0
        unrecognized = 0
        for page_number in range(pdf_document.page_count):
            page_label = page_number + 1
            try:
                student_name = read_page_student_name(
                    pdf_document,
                    page_number,
                    roster_names=roster_names,
                )
                base_name = safe_filename(student_name)
                recognized += 1
            except ValueError as error:
                print_console(f"Page {page_label}: {error}")
                base_name = f"Не распознано_страница_{page_label:04}"
                unrecognized += 1

            output_path = unique_output_path(output_dir, base_name)
            write_single_page(reader, page_number, output_path)
            print_console(f"Page {page_label}: {output_path.name}")

    return recognized, unrecognized


def main() -> int:
    base_dir = Path(__file__).resolve().parent
    work_dir = base_dir / scan_config.WORKS_FOLDER
    if not work_dir.is_dir():
        raise FileNotFoundError(f"Work date folder was not found: {work_dir}")
    if scan_config.QR_RENDER_DPI < 72 or scan_config.QR_RETRY_DPI < 72:
        raise ValueError("QR_RENDER_DPI and QR_RETRY_DPI must be at least 72.")

    source_pdf = select_source_pdf(work_dir)
    roster_names = load_class_roster(base_dir, work_dir)
    output_dir = work_dir / scan_config.OUTPUT_FOLDER

    recognized, unrecognized = split_pdf(source_pdf, output_dir, roster_names)
    print_console(
        f"\nFinished: {recognized} recognized, {unrecognized} unrecognized. "
        f"Output folder: {output_dir}"
    )
    return 0


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except (FileNotFoundError, ValueError, OSError) as error:
        print_console(f"Error: {error}", error=True)
        raise SystemExit(1) from error
