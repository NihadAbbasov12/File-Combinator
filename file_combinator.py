from __future__ import annotations

import csv
import hashlib
import heapq
import os
import pickle
import queue
import shutil
import sys
import tempfile
import threading
import traceback
from datetime import date, datetime, timezone
from pathlib import Path

import tkinter as tk
from tkinter import filedialog, messagebox, ttk

import openpyxl
from openpyxl.utils import get_column_letter

APP_NAME = "File Combinator"
APP_VERSION = "1.0"

XLSX_MAX_ROWS = 1_048_575
CHUNK_SIZE = 100_000

EXCEL_EXTS = {".xlsx", ".xlsm"}
CSV_EXTS = {".csv", ".txt", ".tsv"}
SUPPORTED_EXTS = EXCEL_EXTS | CSV_EXTS

DATE_HINTS = (
    "created_date",
    "created",
    "дата",
    "date",
    "datetime",
    "timestamp",
    "time",
    "время",
)

DATE_FORMATS = (
    "%Y-%m-%d %H:%M:%S",
    "%Y-%m-%d %H:%M",
    "%Y-%m-%d",
    "%Y/%m/%d %H:%M:%S",
    "%Y/%m/%d",
    "%d.%m.%Y %H:%M:%S",
    "%d.%m.%Y %H:%M",
    "%d.%m.%Y",
    "%d/%m/%Y %H:%M:%S",
    "%d/%m/%Y %H:%M",
    "%d/%m/%Y",
    "%m/%d/%Y %H:%M:%S",
    "%m/%d/%Y %H:%M",
    "%m/%d/%Y",
    "%d-%m-%Y %H:%M:%S",
    "%d-%m-%Y",
    "%Y-%m-%dT%H:%M:%S",
)

EXCEL_EPOCH = datetime(1899, 12, 30)
EXCEL_SERIAL_MIN = 1000       # ~1902 год
EXCEL_SERIAL_MAX = 2_958_465  # 9999-12-31

CSV_ENCODINGS = ("utf-8-sig", "utf-8", "cp1251", "latin-1")

DELIMITERS = {
    "Запятая  ,": ",",
    "Точка с запятой  ;": ";",
    "Табуляция": "\t",
    "Вертикальная черта  |": "|",
}


class Cancelled(Exception):
    """Пользователь прервал обработку."""


def parse_date(value) -> datetime | None:
    """Приводит значение к naive datetime. Возвращает None, если не дата."""
    if value is None:
        return None

    if isinstance(value, datetime):
        if value.tzinfo is not None:
            value = value.astimezone(timezone.utc).replace(tzinfo=None)
        return value

    if isinstance(value, date):
        return datetime(value.year, value.month, value.day)

    if isinstance(value, bool):
        return None

    if isinstance(value, (int, float)):
        if EXCEL_SERIAL_MIN <= value <= EXCEL_SERIAL_MAX:
            try:
                return EXCEL_EPOCH + _timedelta_days(float(value))
            except (OverflowError, ValueError):
                return None
        return None

    text = str(value).strip()
    if not text:
        return None

    iso = text.replace("Z", "+00:00") if text.endswith("Z") else text
    try:
        parsed = datetime.fromisoformat(iso)
    except ValueError:
        pass
    else:
        if parsed.tzinfo is not None:
            parsed = parsed.astimezone(timezone.utc).replace(tzinfo=None)
        return parsed

    for fmt in DATE_FORMATS:
        try:
            return datetime.strptime(text, fmt)
        except ValueError:
            continue

    # Число в текстовом виде - возможно, Excel-сериал.
    try:
        number = float(text.replace(",", "."))
    except ValueError:
        return None
    if EXCEL_SERIAL_MIN <= number <= EXCEL_SERIAL_MAX:
        try:
            return EXCEL_EPOCH + _timedelta_days(number)
        except (OverflowError, ValueError):
            return None
    return None


def _timedelta_days(days: float):
    from datetime import timedelta

    return timedelta(days=days)



def detect_csv_dialect(path: Path) -> tuple[str, str]:
    """Определяет кодировку и разделитель CSV-файла."""
    sample = b""
    with open(path, "rb") as handle:
        sample = handle.read(65536)

    encoding = CSV_ENCODINGS[-1]
    text = ""
    for candidate in CSV_ENCODINGS:
        try:
            text = sample.decode(candidate)
        except UnicodeDecodeError:
            continue
        encoding = candidate
        break

    if "\n" in text:
        text = text[: text.rindex("\n")]

    delimiter = ","
    try:
        delimiter = csv.Sniffer().sniff(text, delimiters=",;\t|").delimiter
    except csv.Error:
        first_line = text.splitlines()[0] if text.splitlines() else ""
        counts = {sep: first_line.count(sep) for sep in ",;\t|"}
        best = max(counts, key=counts.get)
        if counts[best] > 0:
            delimiter = best
    return encoding, delimiter


def read_headers(path: Path) -> list[str]:
    """reads header"""
    ext = path.suffix.lower()
    if ext in EXCEL_EXTS:
        workbook = openpyxl.load_workbook(path, read_only=True, data_only=True)
        try:
            sheet = workbook[workbook.sheetnames[0]]
            for row in sheet.iter_rows(values_only=True):
                return _clean_header(row)
            return []
        finally:
            workbook.close()

    encoding, delimiter = detect_csv_dialect(path)
    with open(path, "r", encoding=encoding, newline="", errors="replace") as handle:
        for row in csv.reader(handle, delimiter=delimiter):
            return _clean_header(row)
    return []


def _clean_header(row) -> list[str]:
    values = ["" if cell is None else str(cell).strip() for cell in row]
    while values and not values[-1]:
        values.pop()
    return [name or f"Колонка {index + 1}" for index, name in enumerate(values)]


def iter_rows(path: Path, width: int):
    ext = path.suffix.lower()
    if ext in EXCEL_EXTS:
        workbook = openpyxl.load_workbook(path, read_only=True, data_only=True)
        try:
            sheet = workbook[workbook.sheetnames[0]]
            for index, row in enumerate(sheet.iter_rows(values_only=True)):
                if index == 0:
                    continue
                if all(cell is None for cell in row):
                    continue
                yield _fit(list(row), width)
        finally:
            workbook.close()
        return

    encoding, delimiter = detect_csv_dialect(path)
    with open(path, "r", encoding=encoding, newline="", errors="replace") as handle:
        for index, row in enumerate(csv.reader(handle, delimiter=delimiter)):
            if index == 0:
                continue
            if not any(cell.strip() for cell in row):
                continue
            yield _fit([cell if cell != "" else None for cell in row], width)


def _fit(row: list, width: int) -> list:
    if len(row) < width:
        row.extend([None] * (width - len(row)))
    elif len(row) > width:
        row = row[:width]
    return row



class Combiner:
    """combine files and sort by date range"""

    def __init__(self, files, options, report, cancel_event):
        self.files = [Path(item) for item in files]
        self.options = options
        self._report = report
        self._cancel = cancel_event
        self.temp_dir: Path | None = None
        self.chunk_paths: list[Path] = []
        self.undated_path: Path | None = None

    def log(self, message: str) -> None:
        self._report(("log", message))

    def progress(self, value: float, text: str = "") -> None:
        self._report(("progress", (value, text)))

    def check_cancel(self) -> None:
        if self._cancel.is_set():
            raise Cancelled


    def run(self) -> list[Path]:
        self.temp_dir = Path(tempfile.mkdtemp(prefix="file_combinator_"))
        try:
            headers, file_maps = self.build_schema()
            total_rows, undated, duplicates = self.split_into_chunks(headers, file_maps)
            if total_rows == 0 and undated == 0:
                raise RuntimeError("В выбранных файлах нет строк с данными.")
            if duplicates:
                self.log(f"Удалено дубликатов: {duplicates:,}".replace(",", " "))
            outputs = self.merge_and_write(headers, total_rows, undated)
            return outputs
        finally:
            self.cleanup()

    def build_schema(self):
        headers: list[str] = []
        lookup: dict[str, int] = {}
        file_maps = []

        for path in self.files:
            self.check_cancel()
            try:
                file_headers = read_headers(path)
            except Exception as error:  # noqa: BLE001 - показываем причину пользователю
                raise RuntimeError(f"Не удалось прочитать «{path.name}»: {error}") from error
            if not file_headers:
                self.log(f"Пропущен пустой файл: {path.name}")
                file_maps.append(None)
                continue

            index_map = {}
            for position, name in enumerate(file_headers):
                key = name.strip().lower()
                if key not in lookup:
                    lookup[key] = len(headers)
                    headers.append(name)
                index_map[lookup[key]] = position
            file_maps.append((file_headers, index_map))

        if not headers:
            raise RuntimeError("Не удалось определить колонки ни в одном файле.")

        self.log(f"Общих колонок: {len(headers)}")
        return headers, file_maps

    def _date_index(self, headers: list[str]) -> int:
        column = self.options["date_column"]
        try:
            return headers.index(column)
        except ValueError as error:
            raise RuntimeError(f"Колонка «{column}» не найдена в файлах.") from error

    def _dedup_index(self, headers: list[str]) -> int | None:
        column = self.options.get("dedup_column")
        if not column:
            return None
        try:
            return headers.index(column)
        except ValueError as error:
            raise RuntimeError(f"Колонка «{column}» не найдена в файлах.") from error

    def split_into_chunks(self, headers, file_maps):
        width = len(headers)
        date_index = self._date_index(headers)
        dedup_mode = self.options["dedup_mode"]
        dedup_index = self._dedup_index(headers) if dedup_mode == "column" else None
        seen: set = set()

        buffer: list[tuple[float, list]] = []
        total_rows = 0
        undated = 0
        duplicates = 0
        file_count = len(self.files)

        undated_file = None
        try:
            for file_number, (path, file_map) in enumerate(zip(self.files, file_maps), 1):
                if file_map is None:
                    continue
                self.check_cancel()
                base = (file_number - 1) / file_count
                self.progress(base * 70, f"Чтение {path.name} ({file_number}/{file_count})")
                rows_in_file = 0
                source_width = len(file_map[0])
                index_map = file_map[1]

                try:
                    for source_row in iter_rows(path, source_width):
                        rows_in_file += 1
                        if rows_in_file % 20_000 == 0:
                            self.check_cancel()
                            self.progress(
                                base * 70,
                                f"Чтение {path.name}: {rows_in_file:,} строк".replace(",", " "),
                            )

                        row = [None] * width
                        for target, source in index_map.items():
                            row[target] = source_row[source]

                        if dedup_mode != "none":
                            marker = self._dedup_key(row, dedup_index)
                            if marker in seen:
                                duplicates += 1
                                continue
                            seen.add(marker)

                        parsed = parse_date(row[date_index])
                        if parsed is None:
                            if undated_file is None:
                                self.undated_path = self.temp_dir / "undated.pkl"
                                undated_file = open(self.undated_path, "wb")
                            pickle.dump(row, undated_file, pickle.HIGHEST_PROTOCOL)
                            undated += 1
                            continue

                        buffer.append((parsed.timestamp(), row))
                        total_rows += 1
                        if len(buffer) >= CHUNK_SIZE:
                            self.flush_chunk(buffer)
                            buffer.clear()
                except Cancelled:
                    raise
                except Exception as error:  # noqa: BLE001
                    raise RuntimeError(f"Ошибка чтения «{path.name}»: {error}") from error

                self.log(f"{path.name}: строк {rows_in_file:,}".replace(",", " "))

            if buffer:
                self.flush_chunk(buffer)
                buffer.clear()
        finally:
            if undated_file is not None:
                undated_file.close()

        if undated:
            self.log(f"Строк без распознанной даты: {undated:,}".replace(",", " ")
                     + " (записаны в конец)")
        self.log(f"Всего строк к записи: {total_rows + undated:,}".replace(",", " "))
        return total_rows, undated, duplicates

    def _dedup_key(self, row, dedup_index):
        if dedup_index is not None:
            value = row[dedup_index]
            return "" if value is None else str(value).strip()
        digest = hashlib.blake2b(repr(row).encode("utf-8", "replace"), digest_size=16)
        return digest.digest()

    def flush_chunk(self, buffer: list) -> None:
        self.check_cancel()
        buffer.sort(key=lambda item: item[0], reverse=self.options["order"] == "desc")
        path = self.temp_dir / f"chunk_{len(self.chunk_paths):04d}.pkl"
        with open(path, "wb") as handle:
            for item in buffer:
                pickle.dump(item, handle, pickle.HIGHEST_PROTOCOL)
        self.chunk_paths.append(path)
        self.progress(70, f"Подготовлено частей: {len(self.chunk_paths)}")

    @staticmethod
    def _read_pickles(path: Path):
        with open(path, "rb") as handle:
            while True:
                try:
                    yield pickle.load(handle)
                except EOFError:
                    return

    def sorted_rows(self, total_rows: int, undated: int):
        streams = [self._read_pickles(path) for path in self.chunk_paths]
        descending = self.options["order"] == "desc"
        merged = heapq.merge(*streams, key=lambda item: item[0], reverse=descending)

        done = 0
        expected = max(total_rows + undated, 1)
        for _, row in merged:
            yield row
            done += 1
            if done % 20_000 == 0:
                self.check_cancel()
                self.progress(
                    70 + 30 * done / expected,
                    f"Запись: {done:,} из {expected:,}".replace(",", " "),
                )

        if self.undated_path is not None:
            for row in self._read_pickles(self.undated_path):
                yield row
                done += 1

    def merge_and_write(self, headers, total_rows, undated) -> list[Path]:
        target = Path(self.options["output"])
        rows = self.sorted_rows(total_rows, undated)
        expected = total_rows + undated

        limit = self.options["max_rows"]
        if self.options["format"] == "xlsx":
            limit = min(limit, XLSX_MAX_ROWS) if limit else XLSX_MAX_ROWS

        self.progress(70, "Запись результата")
        if not limit or expected <= limit:
            written = self._write(target, headers, rows, None)
            self.log(f"Записано строк: {written:,}".replace(",", " "))
            return [target]

        parts = (expected + limit - 1) // limit
        outputs = []
        row_iter = iter(rows)
        for part in range(1, parts + 1):
            self.check_cancel()
            part_path = target.with_name(f"{target.stem}_part{part}of{parts}{target.suffix}")
            written = self._write(part_path, headers, row_iter, limit)
            if written == 0:
                break
            outputs.append(part_path)
            self.log(f"{part_path.name}: строк {written:,}".replace(",", " "))
        return outputs

    def _write(self, path: Path, headers, rows, limit) -> int:
        writer = self._write_xlsx if self.options["format"] == "xlsx" else self._write_csv
        try:
            return writer(path, headers, rows, limit)
        except PermissionError as error:
            raise RuntimeError(
                f"Нет доступа к файлу «{path.name}». Скорее всего он открыт в Excel — "
                "закройте его и запустите объединение заново."
            ) from error
        except OSError as error:
            raise RuntimeError(f"Не удалось записать «{path.name}»: {error}") from error

    def _write_xlsx(self, path: Path, headers, rows, limit) -> int:
        workbook = openpyxl.Workbook(write_only=True)
        sheet = workbook.create_sheet("Sheet1")
        sheet.freeze_panes = "A2"
        sheet.append(headers)

        written = 0
        for row in rows:
            sheet.append(row)
            written += 1
            if limit and written >= limit:
                break

        if written:
            sheet.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{written + 1}"
        try:
            workbook.save(path)
        finally:
            workbook.close()
        return written

    def _write_csv(self, path: Path, headers, rows, limit) -> int:
        delimiter = self.options["delimiter"]
        written = 0
        with open(path, "w", encoding="utf-8-sig", newline="") as handle:
            writer = csv.writer(handle, delimiter=delimiter, quoting=csv.QUOTE_MINIMAL)
            writer.writerow(headers)
            for row in rows:
                writer.writerow(
                    [
                        value.strftime("%Y-%m-%d %H:%M:%S")
                        if isinstance(value, datetime)
                        else ("" if value is None else value)
                        for value in row
                    ]
                )
                written += 1
                if limit and written >= limit:
                    break
        return written

    def cleanup(self) -> None:
        if self.temp_dir is None:
            return
        shutil.rmtree(self.temp_dir, ignore_errors=True)


class App(ttk.Frame):
    def __init__(self, master: tk.Tk):
        super().__init__(master, padding=12)
        self.master = master
        self.pack(fill="both", expand=True)

        self.files: list[Path] = []
        self.columns: list[str] = []
        self.queue: queue.Queue = queue.Queue()
        self.cancel_event = threading.Event()
        self.worker: threading.Thread | None = None

        self._build_ui()
        self.master.after(100, self._drain_queue)


    def _build_ui(self) -> None:
        self.master.title(f"{APP_NAME} {APP_VERSION}")
        self.master.minsize(760, 640)

        files_box = ttk.LabelFrame(self, text="Файлы (CSV / XLSX)", padding=8)
        files_box.pack(fill="both", expand=True)

        list_frame = ttk.Frame(files_box)
        list_frame.pack(side="left", fill="both", expand=True)
        scrollbar = ttk.Scrollbar(list_frame, orient="vertical")
        self.file_list = tk.Listbox(
            list_frame, height=7, selectmode="extended", yscrollcommand=scrollbar.set
        )
        scrollbar.config(command=self.file_list.yview)
        self.file_list.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")

        buttons = ttk.Frame(files_box, padding=(8, 0, 0, 0))
        buttons.pack(side="right", fill="y")
        ttk.Button(buttons, text="Добавить файлы", command=self.add_files).pack(fill="x")
        ttk.Button(buttons, text="Добавить папку", command=self.add_folder).pack(fill="x", pady=(4, 0))
        ttk.Button(buttons, text="Убрать", command=self.remove_selected).pack(fill="x", pady=(4, 0))
        ttk.Button(buttons, text="Очистить", command=self.clear_files).pack(fill="x", pady=(4, 0))

        settings = ttk.LabelFrame(self, text="Настройки", padding=8)
        settings.pack(fill="x", pady=(10, 0))
        settings.columnconfigure(1, weight=1)
        settings.columnconfigure(3, weight=1)

        ttk.Label(settings, text="Колонка с датой:").grid(row=0, column=0, sticky="w", pady=3)
        self.date_column = ttk.Combobox(settings, state="readonly", values=[])
        self.date_column.grid(row=0, column=1, sticky="ew", padx=(6, 12), pady=3)

        ttk.Label(settings, text="Порядок:").grid(row=0, column=2, sticky="w", pady=3)
        self.order = ttk.Combobox(
            settings,
            state="readonly",
            values=["По возрастанию (старые сверху)", "По убыванию (новые сверху)"],
        )
        self.order.current(0)
        self.order.grid(row=0, column=3, sticky="ew", padx=(6, 0), pady=3)

        ttk.Label(settings, text="Дубликаты:").grid(row=1, column=0, sticky="w", pady=3)
        self.dedup = ttk.Combobox(
            settings,
            state="readonly",
            values=["Оставить все строки", "Удалить полные копии строк", "Удалить по колонке..."],
        )
        self.dedup.current(0)
        self.dedup.bind("<<ComboboxSelected>>", self._on_dedup_change)
        self.dedup.grid(row=1, column=1, sticky="ew", padx=(6, 12), pady=3)

        ttk.Label(settings, text="Колонка-ключ:").grid(row=1, column=2, sticky="w", pady=3)
        self.dedup_column = ttk.Combobox(settings, state="disabled", values=[])
        self.dedup_column.grid(row=1, column=3, sticky="ew", padx=(6, 0), pady=3)

        ttk.Label(settings, text="Формат результата:").grid(row=2, column=0, sticky="w", pady=3)
        format_frame = ttk.Frame(settings)
        format_frame.grid(row=2, column=1, sticky="ew", padx=(6, 12), pady=3)
        self.out_format = tk.StringVar(value="xlsx")
        ttk.Radiobutton(
            format_frame, text="XLSX", value="xlsx", variable=self.out_format,
            command=self._on_format_change,
        ).pack(side="left")
        ttk.Radiobutton(
            format_frame, text="CSV", value="csv", variable=self.out_format,
            command=self._on_format_change,
        ).pack(side="left", padx=(12, 0))

        ttk.Label(settings, text="Разделитель CSV:").grid(row=2, column=2, sticky="w", pady=3)
        self.delimiter = ttk.Combobox(settings, state="disabled", values=list(DELIMITERS))
        self.delimiter.current(0)
        self.delimiter.grid(row=2, column=3, sticky="ew", padx=(6, 0), pady=3)

        ttk.Label(settings, text="Макс. строк в файле:").grid(row=3, column=0, sticky="w", pady=3)
        self.max_rows = ttk.Entry(settings)
        self.max_rows.insert(0, "0")
        self.max_rows.grid(row=3, column=1, sticky="ew", padx=(6, 12), pady=3)
        ttk.Label(
            settings, text="0 — без разбиения (XLSX всё равно бьётся по лимиту Excel)"
        ).grid(row=3, column=2, columnspan=2, sticky="w", pady=3)

        output = ttk.LabelFrame(self, text="Сохранить как", padding=8)
        output.pack(fill="x", pady=(10, 0))
        output.columnconfigure(0, weight=1)
        self.output_path = ttk.Entry(output)
        self.output_path.grid(row=0, column=0, sticky="ew")
        ttk.Button(output, text="Обзор...", command=self.choose_output).grid(
            row=0, column=1, padx=(6, 0)
        )

        actions = ttk.Frame(self)
        actions.pack(fill="x", pady=(10, 0))
        self.run_button = ttk.Button(actions, text="Объединить", command=self.start)
        self.run_button.pack(side="left")
        self.cancel_button = ttk.Button(
            actions, text="Отмена", command=self.cancel, state="disabled"
        )
        self.cancel_button.pack(side="left", padx=(6, 0))
        self.status = ttk.Label(actions, text="Добавьте файлы для объединения")
        self.status.pack(side="left", padx=(12, 0))

        self.progress = ttk.Progressbar(self, mode="determinate", maximum=100)
        self.progress.pack(fill="x", pady=(8, 0))

        log_box = ttk.LabelFrame(self, text="Журнал", padding=8)
        log_box.pack(fill="both", expand=True, pady=(10, 0))
        log_scroll = ttk.Scrollbar(log_box, orient="vertical")
        self.log_view = tk.Text(
            log_box, height=9, wrap="word", state="disabled", yscrollcommand=log_scroll.set
        )
        log_scroll.config(command=self.log_view.yview)
        self.log_view.pack(side="left", fill="both", expand=True)
        log_scroll.pack(side="right", fill="y")


    def add_files(self) -> None:
        paths = filedialog.askopenfilenames(
            title="Выберите файлы",
            filetypes=[
                ("Таблицы", "*.xlsx *.xlsm *.csv *.txt *.tsv"),
                ("Excel", "*.xlsx *.xlsm"),
                ("CSV / текст", "*.csv *.txt *.tsv"),
                ("Все файлы", "*.*"),
            ],
        )
        self._register(Path(item) for item in paths)

    def add_folder(self) -> None:
        folder = filedialog.askdirectory(title="Выберите папку с файлами")
        if not folder:
            return
        found = [
            item
            for item in sorted(Path(folder).iterdir())
            if item.is_file() and item.suffix.lower() in SUPPORTED_EXTS
        ]
        if not found:
            messagebox.showinfo(APP_NAME, "В папке нет подходящих файлов.")
            return
        self._register(found)

    def _register(self, paths) -> None:
        added = 0
        for path in paths:
            path = Path(path).resolve()
            if path.suffix.lower() == ".xls":
                self.log(f"{path.name}: старый формат .xls не поддерживается, "
                         "сохраните файл как .xlsx")
                continue
            if path in self.files:
                continue
            self.files.append(path)
            self.file_list.insert("end", str(path))
            added += 1
        if added:
            self._refresh_columns()

    def remove_selected(self) -> None:
        for index in sorted(self.file_list.curselection(), reverse=True):
            self.file_list.delete(index)
            del self.files[index]
        self._refresh_columns()

    def clear_files(self) -> None:
        self.files.clear()
        self.file_list.delete(0, "end")
        self._refresh_columns()

    def _refresh_columns(self) -> None:
        if not self.files:
            self.columns = []
            self.date_column.config(values=[])
            self.date_column.set("")
            self.dedup_column.config(values=[])
            self.dedup_column.set("")
            self.status.config(text="Добавьте файлы для объединения")
            return

        columns: list[str] = []
        seen: set[str] = set()
        for path in self.files:
            try:
                headers = read_headers(path)
            except Exception as error:  # noqa: BLE001
                self.log(f"{path.name}: не удалось прочитать заголовки ({error})")
                continue
            for name in headers:
                key = name.strip().lower()
                if key not in seen:
                    seen.add(key)
                    columns.append(name)

        self.columns = columns
        self.date_column.config(values=columns)
        self.dedup_column.config(values=columns)
        if columns:
            self.date_column.set(self._guess_date_column(columns))
            self.dedup_column.set(columns[0])
        self.status.config(text=f"Файлов: {len(self.files)}, колонок: {len(columns)}")
        self._suggest_output()

    @staticmethod
    def _guess_date_column(columns: list[str]) -> str:
        lowered = [name.strip().lower() for name in columns]
        for hint in DATE_HINTS:
            for index, name in enumerate(lowered):
                if hint in name:
                    return columns[index]
        return columns[0]

    def _suggest_output(self) -> None:
        if self.output_path.get().strip() or not self.files:
            return
        extension = ".xlsx" if self.out_format.get() == "xlsx" else ".csv"
        target = self.files[0].parent / f"combined{extension}"
        self.output_path.delete(0, "end")
        self.output_path.insert(0, str(target))

    def choose_output(self) -> None:
        is_xlsx = self.out_format.get() == "xlsx"
        path = filedialog.asksaveasfilename(
            title="Сохранить результат",
            defaultextension=".xlsx" if is_xlsx else ".csv",
            filetypes=[("Excel", "*.xlsx")] if is_xlsx else [("CSV", "*.csv")],
            initialfile=Path(self.output_path.get()).name if self.output_path.get() else None,
        )
        if path:
            self.output_path.delete(0, "end")
            self.output_path.insert(0, path)

    def _on_dedup_change(self, _event=None) -> None:
        by_column = self.dedup.current() == 2
        self.dedup_column.config(state="readonly" if by_column else "disabled")

    def _on_format_change(self) -> None:
        is_csv = self.out_format.get() == "csv"
        self.delimiter.config(state="readonly" if is_csv else "disabled")
        current = self.output_path.get().strip()
        if current:
            wanted = ".csv" if is_csv else ".xlsx"
            self.output_path.delete(0, "end")
            self.output_path.insert(0, str(Path(current).with_suffix(wanted)))

    def _collect_options(self):
        if not self.files:
            raise ValueError("Не выбран ни один файл.")
        if not self.date_column.get():
            raise ValueError("Не выбрана колонка с датой.")
        output = self.output_path.get().strip()
        if not output:
            raise ValueError("Укажите файл для сохранения результата.")

        raw_limit = self.max_rows.get().strip().replace(" ", "") or "0"
        try:
            limit = int(raw_limit)
        except ValueError as error:
            raise ValueError("«Макс. строк в файле» должно быть числом.") from error
        if limit < 0:
            raise ValueError("«Макс. строк в файле» не может быть отрицательным.")

        out_format = self.out_format.get()
        output_path = Path(output).resolve().with_suffix(
            ".xlsx" if out_format == "xlsx" else ".csv"
        )
        if output_path in self.files:
            raise ValueError("Файл результата совпадает с одним из исходных файлов.")

        dedup_index = self.dedup.current()
        dedup_mode = ("none", "row", "column")[dedup_index]

        return {
            "date_column": self.date_column.get(),
            "order": "desc" if self.order.current() == 1 else "asc",
            "dedup_mode": dedup_mode,
            "dedup_column": self.dedup_column.get() if dedup_mode == "column" else None,
            "format": out_format,
            "delimiter": DELIMITERS[self.delimiter.get()],
            "max_rows": limit,
            "output": str(output_path),
        }

    def start(self) -> None:
        if self.worker and self.worker.is_alive():
            return
        try:
            options = self._collect_options()
        except ValueError as error:
            messagebox.showwarning(APP_NAME, str(error))
            return

        target = Path(options["output"])
        if target.exists() and not messagebox.askyesno(
            APP_NAME, f"Файл «{target.name}» уже существует. Перезаписать?"
        ):
            return

        self.log_view.config(state="normal")
        self.log_view.delete("1.0", "end")
        self.log_view.config(state="disabled")

        self.cancel_event.clear()
        self.run_button.config(state="disabled")
        self.cancel_button.config(state="normal")
        self.progress.config(value=0)
        self.log(f"Объединение {len(self.files)} файлов по колонке «{options['date_column']}»")

        files = list(self.files)
        self.worker = threading.Thread(
            target=self._work, args=(files, options), daemon=True
        )
        self.worker.start()

    def _work(self, files, options) -> None:
        combiner = Combiner(files, options, self.queue.put, self.cancel_event)
        try:
            outputs = combiner.run()
            self.queue.put(("done", outputs))
        except Cancelled:
            self.queue.put(("cancelled", None))
        except Exception as error:  # noqa: BLE001 - сообщаем пользователю, не роняем GUI
            self.queue.put(("error", (str(error), traceback.format_exc())))

    def cancel(self) -> None:
        if self.worker and self.worker.is_alive():
            self.cancel_event.set()
            self.status.config(text="Отмена...")


    def _drain_queue(self) -> None:
        try:
            while True:
                kind, payload = self.queue.get_nowait()
                if kind == "log":
                    self.log(payload)
                elif kind == "progress":
                    value, text = payload
                    self.progress.config(value=value)
                    if text:
                        self.status.config(text=text)
                elif kind == "done":
                    self._finish(payload)
                elif kind == "cancelled":
                    self._reset("Отменено пользователем")
                    self.log("Обработка отменена.")
                elif kind == "error":
                    message, details = payload
                    self._reset("Ошибка")
                    self.log(f"ОШИБКА: {message}")
                    self.log(details)
                    messagebox.showerror(APP_NAME, message)
        except queue.Empty:
            pass
        self.master.after(100, self._drain_queue)

    def _finish(self, outputs) -> None:
        self.progress.config(value=100)
        self._reset("Готово")
        names = "\n".join(str(path) for path in outputs)
        self.log("Готово. Результат:")
        self.log(names)
        if messagebox.askyesno(
            APP_NAME, f"Готово!\n\n{names}\n\nОткрыть папку с результатом?"
        ):
            try:
                os.startfile(Path(outputs[0]).parent)
            except OSError as error:
                self.log(f"Не удалось открыть папку: {error}")

    def _reset(self, status: str) -> None:
        self.run_button.config(state="normal")
        self.cancel_button.config(state="disabled")
        self.status.config(text=status)

    def log(self, message: str) -> None:
        self.log_view.config(state="normal")
        self.log_view.insert("end", f"{message}\n")
        self.log_view.see("end")
        self.log_view.config(state="disabled")


def main() -> None:
    root = tk.Tk()
    try:
        root.call("tk", "scaling", 1.25)
    except tk.TclError:
        pass
    app = App(root)

    startup = [
        Path(item)
        for item in sys.argv[1:]
        if Path(item).is_file() and Path(item).suffix.lower() in SUPPORTED_EXTS
    ]
    if startup:
        app._register(startup)

    root.mainloop()


if __name__ == "__main__":
    main()
