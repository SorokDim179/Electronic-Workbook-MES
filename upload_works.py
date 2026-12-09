from __future__ import annotations

import json
import os
import re
import socket
import subprocess
import sys
import tempfile
import time
import urllib.error
import urllib.request
from collections import defaultdict
from pathlib import Path
from types import SimpleNamespace
from urllib.parse import urlsplit

import openpyxl
import pymupdf
from PIL import Image
from playwright.sync_api import (
    Browser,
    BrowserContext,
    FileChooser,
    Locator,
    Page,
    TimeoutError as PlaywrightTimeoutError,
    sync_playwright,
)

upload_config = SimpleNamespace(
    **json.loads(
        Path(__file__).with_name("upload_config.json").read_text(encoding="utf-8")
    )
)


SUPPORTED_IMAGE_EXTENSIONS = {".png", ".jpg", ".jpeg"}
NUMBERED_COPY_SUFFIX = re.compile(r"\s+\(\d+\)$")
WHITESPACE = re.compile(r"\s+")


def normalize_name(value: str) -> str:
    return WHITESPACE.sub(" ", value).strip().casefold().replace("ё", "е")


def load_class_roster(base_dir: Path, works_dir: Path) -> set[str]:
    configured_path = upload_config.STUDENT_LIST_FILE
    class_dir = works_dir.parent.parent
    workbook_path = (
        Path(configured_path)
        if configured_path and Path(configured_path).is_absolute()
        else base_dir / configured_path
        if configured_path
        else class_dir / f"{class_dir.name}.xlsx"
    )
    if not workbook_path.is_file():
        raise FileNotFoundError(
            f"Student list was not found: {workbook_path}. "
            "Set STUDENT_LIST_FILE in upload_config.json."
        )

    workbook = openpyxl.load_workbook(workbook_path, read_only=True, data_only=True)
    try:
        expected_header = upload_config.STUDENT_COLUMN_NAME.strip().casefold()
        for worksheet in workbook.worksheets:
            header = next(
                worksheet.iter_rows(min_row=1, max_row=1, values_only=True),
                (),
            )
            column_index = next(
                (
                    index
                    for index, value in enumerate(header)
                    if isinstance(value, str)
                    and value.strip().casefold() == expected_header
                ),
                None,
            )
            if column_index is None:
                continue

            names = {
                WHITESPACE.sub(" ", str(row[column_index])).strip()
                for row in worksheet.iter_rows(min_row=2, values_only=True)
                if column_index < len(row)
                and row[column_index] is not None
                and str(row[column_index]).strip()
            }
            if names:
                return names
            raise ValueError(
                f"No student names were found in column "
                f"{upload_config.STUDENT_COLUMN_NAME!r} in {workbook_path.name!r}."
            )
        raise ValueError(
            f"Column {upload_config.STUDENT_COLUMN_NAME!r} was not found in "
            f"{workbook_path.name!r}."
        )
    finally:
        workbook.close()


def remove_copy_suffix(stem: str) -> str:
    return NUMBERED_COPY_SUFFIX.sub("", stem).strip()


def collect_work_files(
    works_dir: Path,
    roster_names: set[str],
    temporary_dir: Path,
) -> dict[str, list[Path]]:
    roster_by_normalized_name: dict[str, str] = {}
    for student_name in roster_names:
        normalized = normalize_name(student_name)
        if normalized in roster_by_normalized_name:
            raise ValueError(
                "The class list contains names that are indistinguishable after "
                f"normalization: {student_name!r}"
            )
        roster_by_normalized_name[normalized] = student_name

    work_files: dict[str, list[Path]] = defaultdict(list)
    unmatched: list[str] = []
    unsupported: list[str] = []
    files = sorted(path for path in works_dir.iterdir() if path.is_file())
    for path in files:
        if path.name in {
            upload_config.UPLOAD_PROGRESS_FILE,
            f"{upload_config.UPLOAD_PROGRESS_FILE}.tmp",
        }:
            continue
        if path.suffix.casefold() not in SUPPORTED_IMAGE_EXTENSIONS | {".pdf"}:
            unsupported.append(path.name)
            continue

        normalized = normalize_name(remove_copy_suffix(path.stem))
        student_name = roster_by_normalized_name.get(normalized)
        if student_name is None:
            unmatched.append(path.name)
            continue

        if path.suffix.casefold() == ".pdf":
            work_files[student_name].extend(
                convert_pdf_to_images(path, temporary_dir)
            )
        else:
            work_files[student_name].append(path)

    problems = []
    if unmatched:
        problems.append("Files not matching any student name:\n  " + "\n  ".join(unmatched))
    if unsupported:
        problems.append("Unsupported files in work folder:\n  " + "\n  ".join(unsupported))
    if problems:
        raise ValueError("\n".join(problems))

    if not work_files:
        raise ValueError(f"No supported work files found in {works_dir}.")
    return dict(work_files)


def convert_pdf_to_images(pdf_path: Path, temporary_dir: Path) -> list[Path]:
    if upload_config.PDF_RENDER_DPI < 72:
        raise ValueError("PDF_RENDER_DPI must be at least 72.")

    rendered_files: list[Path] = []
    with pymupdf.open(pdf_path) as document:
        for page_number, page in enumerate(document, start=1):
            pixmap = page.get_pixmap(dpi=upload_config.PDF_RENDER_DPI, alpha=False)
            image = Image.frombytes("RGB", (pixmap.width, pixmap.height), pixmap.samples)
            image_path = temporary_dir / f"{pdf_path.stem}_{page_number:04}.jpg"
            image.save(image_path, format="JPEG", quality=92, optimize=True)
            rendered_files.append(image_path)

    if not rendered_files:
        raise ValueError(f"PDF has no pages: {pdf_path}")
    return rendered_files


def load_progress(progress_path: Path) -> dict[str, list[str]]:
    if not progress_path.exists():
        return {}
    try:
        data = json.loads(progress_path.read_text(encoding="utf-8"))
    except json.JSONDecodeError as error:
        raise ValueError(f"Upload progress file is invalid: {progress_path}") from error
    if not isinstance(data, dict):
        raise ValueError(f"Upload progress file has an unexpected format: {progress_path}")
    uploaded = data.get("uploaded")
    if not isinstance(uploaded, dict) or any(
        not isinstance(name, str)
        or not isinstance(files, list)
        or not all(isinstance(item, str) for item in files)
        for name, files in uploaded.items()
    ):
        raise ValueError(f"Upload progress file has an unexpected format: {progress_path}")
    return uploaded


def save_progress(progress_path: Path, uploaded: dict[str, list[str]]) -> None:
    temporary_path = progress_path.with_suffix(progress_path.suffix + ".tmp")
    temporary_path.write_text(
        json.dumps({"uploaded": uploaded}, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )
    last_error: PermissionError | None = None
    for attempt in range(8):
        try:
            temporary_path.replace(progress_path)
            return
        except PermissionError as error:
            last_error = error
            if attempt < 7:
                time.sleep(min(0.25 * (2**attempt), 2))

    raise PermissionError(
        f"Не удалось сохранить прогресс в {progress_path}: файл занят или "
        "заблокирован синхронизацией/антивирусом. Временная копия сохранена "
        f"в {temporary_path}; закройте программы, использующие файл, дождитесь "
        "завершения синхронизации и повторите запуск."
    ) from last_error


def build_upload_plan(work_files: dict[str, list[Path]], uploaded: dict[str, list[str]]) -> dict[str, list[Path]]:
    plan: dict[str, list[Path]] = {}
    for student_name in sorted(work_files, key=normalize_name):
        source_names = sorted(path.name for path in work_files[student_name])
        if uploaded.get(student_name) == source_names:
            continue
        plan[student_name] = work_files[student_name]
    return plan


def find_student_rows(page: Page, roster_names: set[str]) -> list[tuple[str, Locator]]:
    row_locators = page.get_by_role("row")
    rows_by_name: dict[str, Locator] = {}
    normalized_roster = {normalize_name(name): name for name in roster_names}

    for row_index in range(row_locators.count()):
        row = row_locators.nth(row_index)
        row_text = normalize_name(row.inner_text())
        matches = [
            student_name
            for normalized_name, student_name in normalized_roster.items()
            if re.search(rf"(?<!\w){re.escape(normalized_name)}(?!\w)", row_text)
        ]
        if len(matches) > 1:
            raise ValueError(
                "A visible table row matched multiple class-list names: "
                f"{matches!r}. Stop to avoid attaching work to the wrong student."
            )
        if matches:
            student_name = matches[0]
            if student_name in rows_by_name:
                raise ValueError(
                    f"More than one visible row matches {student_name!r}; "
                    "stop to avoid a duplicate or incorrect upload."
                )
            rows_by_name[student_name] = row

    return sorted(rows_by_name.items(), key=lambda item: normalize_name(item[0]))


def find_student_row(page: Page, student_name: str) -> Locator:
    matching_rows = find_student_rows(page, {student_name})
    if not matching_rows:
        raise ValueError(
            f"No visible table row matches {student_name!r}. No files were attached."
        )
    return matching_rows[0][1]


def find_attach_control(student_row: Locator) -> Locator | None:
    attach_control = student_row.get_by_role(
        "button",
        name=re.compile(re.escape(upload_config.ATTACH_BUTTON_TEXT), re.IGNORECASE),
    )
    control_count = attach_control.count()
    if control_count == 0:
        attach_control = student_row.get_by_text(
            upload_config.ATTACH_BUTTON_TEXT,
            exact=True,
        )
        control_count = attach_control.count()
    if control_count > 1:
        raise ValueError(
            f"More than one '{upload_config.ATTACH_BUTTON_TEXT}' control was "
            f"found in a student row ({control_count})."
        )
    return attach_control if control_count == 1 else None


def row_contains_files(student_row: Locator, files: list[Path]) -> bool:
    return all(
        student_row.get_by_text(path.name, exact=False).count() > 0
        for path in files
    )


def row_indicates_uploaded_work(student_row: Locator) -> bool:
    check_control = student_row.get_by_text("Проверить", exact=True)
    control_count = check_control.count()
    if control_count > 1:
        raise ValueError(
            "More than one 'Проверить' control was found in a student row."
        )
    return control_count == 1 and check_control.is_visible()


def wait_for_attachment(
    page: Page,
    student_name: str,
    files: list[Path],
    timeout_ms: int = 60_000,
) -> None:
    deadline = time.monotonic() + timeout_ms / 1000
    while time.monotonic() < deadline:
        matching_rows = find_student_rows(page, {student_name})
        if not matching_rows:
            page.wait_for_timeout(250)
            continue

        student_row = matching_rows[0][1]
        if row_contains_files(student_row, files) or row_indicates_uploaded_work(
            student_row
        ):
            return
        page.wait_for_timeout(250)

    raise PlaywrightTimeoutError(
        f"Портал не подтвердил прикрепление файлов для {student_name} "
        f"за {timeout_ms // 1000} секунд. Прогресс не сохранён."
    )


def choose_files(
    page: Page,
    student_name: str,
    student_row: Locator,
    files: list[Path],
) -> bool:
    attach_control = find_attach_control(student_row)
    if attach_control is None:
        if row_contains_files(student_row, files) or row_indicates_uploaded_work(
            student_row
        ):
            return False
        raise ValueError(
            f"Не найдена кнопка '{upload_config.ATTACH_BUTTON_TEXT}' для "
            f"{student_name}, и файлы не отображаются в строке."
        )
    if not attach_control.is_visible():
        raise ValueError(
            f"The '{upload_config.ATTACH_BUTTON_TEXT}' control for this student "
            f"row ({student_name}) is not visible. No files were attached."
        )
    attach_control.click()

    choose_button = page.get_by_role(
        "button",
        name=re.compile(re.escape(upload_config.CHOOSE_FILE_BUTTON_TEXT), re.IGNORECASE),
    )
    choose_button.wait_for(state="visible", timeout=15_000)
    if choose_button.count() != 1:
        raise ValueError(
            f"Expected one '{upload_config.CHOOSE_FILE_BUTTON_TEXT}' button, "
            f"found {choose_button.count()}."
        )

    with page.expect_file_chooser(timeout=15_000) as chooser_info:
        choose_button.click()
    chooser: FileChooser = chooser_info.value
    chooser.set_files([str(path.resolve()) for path in files])
    page.keyboard.press("Escape")
    wait_for_attachment(page, student_name, files)
    return True


def find_next_page_control(page: Page) -> Locator | None:
    pagination_label = page.get_by_text("К странице", exact=True)
    label_count = pagination_label.count()
    if label_count != 1:
        raise ValueError(
            f"Ожидалась одна подпись «К странице», найдено {label_count}."
        )

    pagination: Locator = pagination_label
    for _ in range(6):
        pagination = pagination.locator("xpath=..")
        page_number_buttons = pagination.get_by_role(
            "button",
            name=re.compile(r"Перейти на страницу \d+", re.IGNORECASE),
        )
        if page_number_buttons.count() < 2:
            continue

        buttons = pagination.get_by_role("button")
        visible_buttons = [
            buttons.nth(index)
            for index in range(buttons.count())
            if buttons.nth(index).is_visible()
        ]
        if len(visible_buttons) >= page_number_buttons.count() + 2:
            next_page_button = visible_buttons[-1]
            return None if next_page_button.is_disabled() else next_page_button

    raise ValueError(
        "Не удалось определить стрелку перехода в блоке «К странице»."
    )


def wait_for_page_change(
    page: Page,
    roster_names: set[str],
    previous_signature: tuple[str, ...],
    timeout_ms: int = 20_000,
) -> tuple[str, ...]:
    deadline = time.monotonic() + timeout_ms / 1000
    while time.monotonic() < deadline:
        rows = find_student_rows(page, roster_names)
        signature = current_page_signature(rows)
        if signature and signature != previous_signature:
            return signature
        page.wait_for_timeout(250)

    raise PlaywrightTimeoutError(
        "После перехода список учащихся не изменился. "
        "Загрузчик остановлен; сохранённый прогресс не потерян."
    )


def current_page_signature(rows: list[tuple[str, Locator]]) -> tuple[str, ...]:
    return tuple(name for name, _row in rows)


def print_upload_progress(completed_files: int, total_files: int) -> None:
    if total_files <= 0:
        return
    width = 30
    completed_files = min(completed_files, total_files)
    filled = width * completed_files // total_files
    bar = "#" * filled + "-" * (width - filled)
    percent = 100 * completed_files // total_files
    print(
        f"Прогресс файлов: [{bar}] {completed_files}/{total_files} ({percent}%)"
    )


def upload_visible_pages(
    page: Page,
    roster_names: set[str],
    upload_plan: dict[str, list[Path]],
    uploaded: dict[str, list[str]],
    progress_path: Path,
) -> None:
    visited_signatures: set[tuple[str, ...]] = set()
    total_files = sum(len(files) for files in upload_plan.values())
    completed_files = 0
    print_upload_progress(completed_files, total_files)

    while True:
        rows = find_student_rows(page, roster_names)
        signature = current_page_signature(rows)
        if not signature:
            raise ValueError(
                "No student rows from the configured class list are visible. "
                "In the browser, open the target work table and set the class, "
                "group and task filters before continuing."
            )
        if signature in visited_signatures:
            raise ValueError(
                "Уже обработанная страница встретилась повторно. "
                "Загрузчик остановлен, чтобы не зациклиться."
            )
        visited_signatures.add(signature)

        visible_plan = [
            student_name
            for student_name, _row in rows
            if student_name in upload_plan
            and uploaded.get(student_name)
            != sorted(path.name for path in upload_plan[student_name])
        ]
        print(f"\nНа текущей странице учеников из списка: {len(rows)}.")
        if not visible_plan:
            print("На этой странице нет ожидающих загрузки работ.")
        else:
            for student_name in visible_plan:
                files = upload_plan[student_name]
                row = find_student_row(page, student_name)
                newly_uploaded = choose_files(page, student_name, row, files)
                if uploaded.get(student_name) != sorted(path.name for path in files):
                    uploaded[student_name] = sorted(path.name for path in files)
                    save_progress(progress_path, uploaded)
                completed_files += len(files)
                status = "Загружено" if newly_uploaded else "Уже прикреплено"
                print(f"{status}: {student_name}")
                print_upload_progress(completed_files, total_files)

        uploaded_names = {
            name
            for name in upload_plan
            if uploaded.get(name) == sorted(path.name for path in upload_plan[name])
        }
        if len(uploaded_names) == len(upload_plan):
            print("\nВсе работы из выбранной папки отмечены как загруженные.")
            return

        next_page_control = find_next_page_control(page)
        if next_page_control is None:
            missing_students = sorted(
                set(upload_plan) - uploaded_names,
                key=normalize_name,
            )
            raise ValueError(
                "Следующая страница не найдена, но остались незагруженные "
                "учащиеся: " + ", ".join(missing_students)
            )
        next_page_control.click()
        wait_for_page_change(page, roster_names, signature)


def chrome_debug_endpoint_url() -> str:
    return (
        f"http://127.0.0.1:{upload_config.BROWSER_REMOTE_DEBUGGING_PORT}"
        "/json/version"
    )


def chrome_debug_endpoint_available() -> bool:
    try:
        with urllib.request.urlopen(chrome_debug_endpoint_url(), timeout=1) as response:
            details = json.loads(response.read().decode("utf-8"))
    except (urllib.error.URLError, TimeoutError, json.JSONDecodeError):
        return False
    return isinstance(details, dict) and bool(details.get("webSocketDebuggerUrl"))


def launch_chrome(profile_dir: Path) -> subprocess.Popen[bytes]:
    executable = Path(upload_config.BROWSER_EXECUTABLE_PATH)
    if not executable.is_file():
        raise FileNotFoundError(f"Google Chrome не найден: {executable}")

    port = upload_config.BROWSER_REMOTE_DEBUGGING_PORT
    with socket.socket() as port_check:
        try:
            port_check.bind(("127.0.0.1", port))
        except OSError as error:
            raise OSError(
                f"Порт управления Chrome {port} уже занят. Закройте Chrome и "
                "повторите запуск."
            ) from error

    command = [
        str(executable),
        "--remote-debugging-address=127.0.0.1",
        f"--remote-debugging-port={port}",
        f"--user-data-dir={profile_dir}",
        "--no-first-run",
        "--new-window",
        "about:blank",
    ]
    return subprocess.Popen(
        command,
        stdin=subprocess.DEVNULL,
        stdout=subprocess.DEVNULL,
        stderr=subprocess.DEVNULL,
    )


def wait_for_chrome_debug_endpoint(
    process: subprocess.Popen[bytes],
) -> None:
    deadline = time.monotonic() + 30
    while time.monotonic() < deadline:
        if process.poll() is not None:
            raise OSError(
                "Google Chrome завершился до включения режима управления. "
                "Закройте все его окна и повторите запуск."
            )
        try:
            with urllib.request.urlopen(chrome_debug_endpoint_url(), timeout=1) as response:
                details = json.loads(response.read().decode("utf-8"))
            if isinstance(details, dict) and details.get("webSocketDebuggerUrl"):
                return
        except (urllib.error.URLError, TimeoutError, json.JSONDecodeError):
            time.sleep(0.25)

    raise OSError(
        "Не удалось подключиться к Google Chrome. Закройте все его окна "
        "и повторите запуск."
    )


def find_portal_page(
    contexts: list[BrowserContext],
    portal_host: str,
) -> Page | None:
    return next(
        (
            page
            for context in contexts
            for page in context.pages
            if urlsplit(page.url).netloc.casefold() == portal_host
        ),
        None,
    )


def open_portal_and_upload(
    roster_names: set[str],
    upload_plan: dict[str, list[Path]],
    uploaded: dict[str, list[str]],
    progress_path: Path,
) -> None:
    if chrome_debug_endpoint_available():
        print(
            f"\nПодключаюсь к уже запущенному Chrome через порт "
            f"{upload_config.BROWSER_REMOTE_DEBUGGING_PORT}."
        )
    else:
        configured_profile = Path(upload_config.BROWSER_PROFILE_FOLDER)
        if configured_profile.is_absolute():
            profile_dir = configured_profile
        else:
            local_data = Path(os.environ.get("LOCALAPPDATA", Path.home()))
            profile_dir = local_data / configured_profile
        profile_dir.mkdir(parents=True, exist_ok=True)
        process = launch_chrome(profile_dir)
        wait_for_chrome_debug_endpoint(process)

    with sync_playwright() as playwright:
        browser: Browser = playwright.chromium.connect_over_cdp(
            f"http://127.0.0.1:{upload_config.BROWSER_REMOTE_DEBUGGING_PORT}",
            timeout=30_000,
        )
        try:
            contexts: list[BrowserContext] = browser.contexts
            if not contexts:
                raise OSError("Не удалось получить профиль Google Chrome.")
            portal_host = urlsplit(upload_config.PORTAL_URL).netloc.casefold()
            print(
                f"\nВ окне Chrome, управляемом загрузчиком, откройте "
                f"{upload_config.PORTAL_URL}, войдите при необходимости и "
                "перейдите к списку учащихся. Обычное отдельное окно Chrome "
                "недоступно программе."
            )
            print(
                "Проверьте класс, группу, тип и дату задания. Пароль программа "
                "не запрашивает и не сохраняет."
            )
            page = None
            while page is None:
                answer = input(
                    "Когда список учащихся открыт, нажмите Enter для проверки "
                    "(q — завершить): "
                ).strip().casefold()
                if answer == "q":
                    print("Работа загрузчика остановлена.")
                    return
                page = find_portal_page(contexts, portal_host)
                if page is None:
                    print(
                        "В управляемом Chrome пока нет вкладки портала. "
                        "Откройте её именно в этом окне и нажмите Enter ещё раз."
                    )
            upload_visible_pages(page, roster_names, upload_plan, uploaded, progress_path)
        finally:
            browser.close()


def resolve_works_folder(base_dir: Path) -> Path:
    configured_folder = Path(upload_config.WORKS_FOLDER)
    works_dir = (
        configured_folder
        if configured_folder.is_absolute()
        else base_dir / configured_folder
    )
    if not works_dir.is_dir():
        raise FileNotFoundError(f"Work folder was not found: {works_dir}")
    return works_dir


def main() -> int:
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            stream.reconfigure(encoding="utf-8", errors="backslashreplace")

    base_dir = Path(__file__).resolve().parent
    works_dir = resolve_works_folder(base_dir)
    roster_names = load_class_roster(base_dir, works_dir)
    progress_path = works_dir / upload_config.UPLOAD_PROGRESS_FILE
    uploaded = load_progress(progress_path)

    with tempfile.TemporaryDirectory(prefix="student_work_upload_") as temporary_folder:
        work_files = collect_work_files(
            works_dir,
            roster_names,
            Path(temporary_folder),
        )
        upload_plan = build_upload_plan(work_files, uploaded)
        if not upload_plan:
            print("Все распознанные работы уже отмечены загруженными.")
            return 0

        print(f"Папка работ: {works_dir}")
        class_dir = works_dir.parent.parent
        print(f"Список класса: {class_dir / f'{class_dir.name}.xlsx'}")
        missing_students = sorted(
            roster_names - set(work_files),
            key=normalize_name,
        )
        if missing_students:
            print("\nДля этих учащихся файл в папке не найден:")
            for student_name in missing_students:
                print(f"  - {student_name}")
        print(f"Работ к загрузке: {sum(len(files) for files in upload_plan.values())}")
        for student_name, files in upload_plan.items():
            print(f"\n{student_name}")
            for path in files:
                print(f"  - {path.name}")

        confirmation = input(
            "\nПроверьте папку работ и список файлов. "
            "Нажмите Enter для начала загрузки или q для отмены: "
        ).strip().casefold()
        if confirmation == "q":
            print("Загрузка отменена; файлы не отправлялись.")
            return 0

        open_portal_and_upload(
            roster_names,
            upload_plan,
            uploaded,
            progress_path,
        )

    return 0


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except (FileNotFoundError, ValueError, OSError, PlaywrightTimeoutError) as error:
        print(f"Ошибка: {error}", file=sys.stderr)
        raise SystemExit(1) from error
