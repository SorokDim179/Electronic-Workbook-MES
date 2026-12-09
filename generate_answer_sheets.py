from __future__ import annotations

import json
from io import BytesIO
from pathlib import Path
from types import SimpleNamespace

import openpyxl
import qrcode
from docx import Document
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_ROW_HEIGHT_RULE, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm, Pt
from PIL import Image, ImageDraw
from qrcode.constants import ERROR_CORRECT_Q

config = SimpleNamespace(
    **json.loads(
        Path(__file__).with_name("config.json").read_text(encoding="utf-8")
    )
)


def page_dimensions_mm() -> tuple[float, float]:
    width = float(config.PAPER_WIDTH_MM)
    height = float(config.PAPER_HEIGHT_MM)
    orientation = config.PAGE_ORIENTATION.casefold()

    if width <= 0 or height <= 0:
        raise ValueError("PAPER_WIDTH_MM and PAPER_HEIGHT_MM must be positive.")
    if orientation not in {"portrait", "landscape"}:
        raise ValueError('PAGE_ORIENTATION must be "portrait" or "landscape".')
    if (orientation == "portrait" and width > height) or (
        orientation == "landscape" and width < height
    ):
        width, height = height, width
    return width, height


def load_students(workbook_path: Path) -> tuple[str, list[tuple[int, str]]]:
    if not workbook_path.is_file():
        raise FileNotFoundError(f"Excel workbook was not found: {workbook_path}")

    workbook = openpyxl.load_workbook(workbook_path, read_only=True, data_only=True)
    try:
        if config.WORKSHEET_NAME is not None:
            if config.WORKSHEET_NAME not in workbook.sheetnames:
                raise ValueError(
                    f"Worksheet {config.WORKSHEET_NAME!r} was not found in "
                    f"{workbook_path.name!r}. Available sheets: {workbook.sheetnames}"
                )
            worksheets = [workbook[config.WORKSHEET_NAME]]
        else:
            worksheets = workbook.worksheets

        selected_sheet = None
        student_column = None
        expected_header = config.STUDENT_COLUMN_NAME.strip().casefold()
        for worksheet in worksheets:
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
            searched_sheets = [worksheet.title for worksheet in worksheets]
            raise ValueError(
                f"Column {config.STUDENT_COLUMN_NAME!r} was not found in the first "
                f"row of these worksheets: {searched_sheets}"
            )

        students: list[tuple[int, str]] = []
        for row_number, row in enumerate(
            selected_sheet.iter_rows(min_row=2, values_only=True),
            start=2,
        ):
            if student_column >= len(row) or row[student_column] is None:
                continue
            name = str(row[student_column]).strip()
            if name:
                students.append((row_number, name))

        if not students:
            raise ValueError(
                f"No student names were found in column "
                f"{config.STUDENT_COLUMN_NAME!r} on worksheet "
                f"{selected_sheet.title!r}."
            )
        return selected_sheet.title, students
    finally:
        workbook.close()


def make_qr_image(payload: str) -> BytesIO:
    qr = qrcode.QRCode(
        version=None,
        error_correction=ERROR_CORRECT_Q,
        box_size=8,
        border=4,
    )
    qr.add_data(payload)
    qr.make(fit=True)
    image = qr.make_image(fill_color="black", back_color="white").convert("RGB")
    image_stream = BytesIO()
    image.save(image_stream, format="PNG")
    image_stream.seek(0)
    return image_stream


def make_grid_image(width_mm: float, height_mm: float) -> BytesIO:
    if config.GRID_CELL_MM <= 0 or config.GRID_RENDER_DPI <= 0:
        raise ValueError("GRID_CELL_MM and GRID_RENDER_DPI must be positive.")

    pixels_per_mm = config.GRID_RENDER_DPI / 25.4
    width_px = max(1, round(width_mm * pixels_per_mm))
    height_px = max(1, round(height_mm * pixels_per_mm))
    cell_px = config.GRID_CELL_MM * pixels_per_mm

    image = Image.new("RGB", (width_px + 1, height_px + 1), "white")
    draw = ImageDraw.Draw(image)
    line_width = max(1, round(config.GRID_LINE_WIDTH_MM * pixels_per_mm))
    border_width = max(1, round(config.GRID_BORDER_WIDTH_MM * pixels_per_mm))

    index = 0
    while round(index * cell_px) < width_px:
        x = round(index * cell_px)
        draw.line((x, 0, x, height_px), fill=config.GRID_LINE_COLOR, width=line_width)
        index += 1

    index = 0
    while round(index * cell_px) < height_px:
        y = round(index * cell_px)
        draw.line((0, y, width_px, y), fill=config.GRID_LINE_COLOR, width=line_width)
        index += 1

    draw.rectangle(
        (0, 0, width_px, height_px),
        outline=config.GRID_BORDER_COLOR,
        width=border_width,
    )

    image_stream = BytesIO()
    image.save(image_stream, format="PNG", dpi=(config.GRID_RENDER_DPI,) * 2)
    image_stream.seek(0)
    return image_stream


def set_cell_margins_to_zero(cell) -> None:
    cell_properties = cell._tc.get_or_add_tcPr()
    margins = cell_properties.first_child_found_in("w:tcMar")
    if margins is None:
        margins = OxmlElement("w:tcMar")
        cell_properties.append(margins)

    for side in ("top", "start", "bottom", "end"):
        element = margins.find(qn(f"w:{side}"))
        if element is None:
            element = OxmlElement(f"w:{side}")
            margins.append(element)
        element.set(qn("w:w"), "0")
        element.set(qn("w:type"), "dxa")


def add_student_page(
    document: Document,
    page_width_mm: float,
    grid_height_mm: float,
    grid_image: BytesIO,
    sheet_name: str,
    row_number: int,
    student_name: str,
    workbook_name: str,
) -> None:
    content_width_mm = (
        page_width_mm - config.MARGIN_LEFT_MM - config.MARGIN_RIGHT_MM
    )
    header_height_mm = config.QR_SIZE_MM + config.HEADER_EXTRA_HEIGHT_MM

    header = document.add_table(rows=1, cols=2)
    header.alignment = WD_TABLE_ALIGNMENT.CENTER
    header.autofit = False
    header.columns[0].width = Mm(content_width_mm - config.QR_SIZE_MM - 4)
    header.columns[1].width = Mm(config.QR_SIZE_MM + 4)
    header_row = header.rows[0]
    header_row.height = Mm(header_height_mm)
    header_row.height_rule = WD_ROW_HEIGHT_RULE.EXACTLY

    name_cell, qr_cell = header_row.cells
    name_cell.width = Mm(content_width_mm - config.QR_SIZE_MM - 4)
    qr_cell.width = Mm(config.QR_SIZE_MM + 4)
    name_cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
    qr_cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
    set_cell_margins_to_zero(name_cell)
    set_cell_margins_to_zero(qr_cell)

    name_paragraph = name_cell.paragraphs[0]
    name_paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
    name_paragraph.paragraph_format.space_before = Pt(0)
    name_paragraph.paragraph_format.space_after = Pt(0)
    name_run = name_paragraph.add_run(student_name)
    name_run.bold = True
    name_run.font.name = config.FONT_NAME
    name_run.font.size = Pt(config.STUDENT_NAME_FONT_PT)

    qr_paragraph = qr_cell.paragraphs[0]
    qr_paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    qr_paragraph.paragraph_format.space_before = Pt(0)
    qr_paragraph.paragraph_format.space_after = Pt(0)
    payload = json.dumps(
        {
            "student_id": f"{sheet_name}:{row_number}",
            "student_name": student_name,
            "source": workbook_name,
        },
        ensure_ascii=False,
        separators=(",", ":"),
    )
    qr_paragraph.add_run().add_picture(
        make_qr_image(payload),
        width=Mm(config.QR_SIZE_MM),
        height=Mm(config.QR_SIZE_MM),
    )

    grid_paragraph = document.add_paragraph()
    grid_paragraph.paragraph_format.space_before = Mm(config.HEADER_GRID_GAP_MM)
    grid_paragraph.paragraph_format.space_after = Pt(0)
    grid_paragraph.paragraph_format.line_spacing = 1
    grid_image.seek(0)
    grid_paragraph.add_run().add_picture(
        grid_image,
        width=Mm(content_width_mm),
        height=Mm(grid_height_mm),
    )


def main() -> None:
    base_dir = Path(__file__).resolve().parent
    workbook_path = base_dir / config.WORKBOOK_FILE
    sheet_name, students = load_students(workbook_path)

    page_width_mm, page_height_mm = page_dimensions_mm()
    margins = (
        config.MARGIN_TOP_MM,
        config.MARGIN_BOTTOM_MM,
        config.MARGIN_LEFT_MM,
        config.MARGIN_RIGHT_MM,
    )
    if any(margin < 0 for margin in margins):
        raise ValueError("Page margins cannot be negative.")
    if config.QR_SIZE_MM <= 0 or config.STUDENT_NAME_FONT_PT <= 0:
        raise ValueError("QR_SIZE_MM and STUDENT_NAME_FONT_PT must be positive.")

    content_width_mm = page_width_mm - config.MARGIN_LEFT_MM - config.MARGIN_RIGHT_MM
    available_height_mm = page_height_mm - config.MARGIN_TOP_MM - config.MARGIN_BOTTOM_MM
    header_height_mm = config.QR_SIZE_MM + config.HEADER_EXTRA_HEIGHT_MM
    grid_height_mm = (
        available_height_mm
        - header_height_mm
        - config.HEADER_GRID_GAP_MM
        - config.PAGE_BREAK_RESERVE_MM
    )
    if content_width_mm <= 0 or grid_height_mm <= 0:
        raise ValueError("Margins and header settings leave no room for the answer grid.")
    if config.QR_SIZE_MM + 4 >= content_width_mm:
        raise ValueError("QR_SIZE_MM leaves no room for the student's name.")
    if config.HEADER_GRID_GAP_MM < 0 or config.PAGE_BREAK_RESERVE_MM < 0:
        raise ValueError("Header gap and page-break reserve cannot be negative.")

    document = Document()
    section = document.sections[0]
    section.page_width = Mm(page_width_mm)
    section.page_height = Mm(page_height_mm)
    section.top_margin = Mm(config.MARGIN_TOP_MM)
    section.bottom_margin = Mm(config.MARGIN_BOTTOM_MM)
    section.left_margin = Mm(config.MARGIN_LEFT_MM)
    section.right_margin = Mm(config.MARGIN_RIGHT_MM)

    normal_style = document.styles["Normal"]
    normal_style.font.name = config.FONT_NAME
    normal_style.font.size = Pt(11)
    grid_image = make_grid_image(content_width_mm, grid_height_mm)

    for index, (row_number, student_name) in enumerate(students):
        if index:
            page_break = document.add_paragraph()
            page_break.paragraph_format.space_before = Pt(0)
            page_break.paragraph_format.space_after = Pt(0)
            page_break.add_run().add_break(WD_BREAK.PAGE)

        add_student_page(
            document=document,
            page_width_mm=page_width_mm,
            grid_height_mm=grid_height_mm,
            grid_image=grid_image,
            sheet_name=sheet_name,
            row_number=row_number,
            student_name=student_name,
            workbook_name=workbook_path.name,
        )

    output_directory = workbook_path.parent
    output_path = output_directory / config.OUTPUT_FILENAME
    document.save(output_path)
    print(f"Created {len(students)} answer sheets: {output_path}")


if __name__ == "__main__":
    main()
