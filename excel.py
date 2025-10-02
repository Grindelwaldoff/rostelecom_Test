from __future__ import annotations

import sys
import argparse
from pathlib import Path
from dataclasses import dataclass

from openpyxl import Workbook, load_workbook
from openpyxl.worksheet.worksheet import Worksheet

TARGET_COLUMNS: tuple[str] = (
    "ФИО",
    "Должность",
    "Отдел",
    "Дата найма",
    "Зарплата",
)


class ExcelProcessingError(Exception):
    pass


@dataclass(frozen=True)
class FilterCriteria:
    column: str
    value: str

    def normalized_column(self) -> str:
        return normalize(self.column, casefold=True)

    def normalized_value(self) -> str:
        return normalize(self.value, casefold=True)


@dataclass(frozen=True)
class ProcessParams:
    source_path: Path
    destination_path: Path
    criteria: FilterCriteria

    @classmethod
    def from_strings(
        cls, source_path: str, destination_path: str, column: str, value: str
    ) -> "ProcessParams":
        return cls(
            Path(source_path),
            Path(destination_path),
            FilterCriteria(column, value),
        )

    def validate(self) -> None:
        if not self.source_path:
            raise ExcelProcessingError("Не выбран входной файл")
        if not self.source_path.is_file():
            raise ExcelProcessingError(f"Файл не найден: {self.source_path}")
        if not self.destination_path:
            raise ExcelProcessingError(
                "Не указан путь для сохранения результата"
            )
        destination_dir = self.destination_path.parent
        if destination_dir and not destination_dir.exists():
            raise ExcelProcessingError(
                f"Каталог для сохранения не существует: {destination_dir}"
            )
        if not self.criteria.column:
            raise ExcelProcessingError(
                "Не указано название столбца для фильтра"
            )
        if self.criteria.value is None:
            raise ExcelProcessingError("Не указано значение для фильтра")


def normalize(value: object, *, casefold: bool = False) -> str:
    text = "" if value is None else str(value).strip()
    return text.casefold() if casefold else text


class ExcelProcessor:
    """Фильтрует данные в Excel по заданному столбцу."""

    def __init__(self, target_columns: tuple[str] = TARGET_COLUMNS):
        self._target_columns = tuple(target_columns)

    def build_header_mapping(self, headers: tuple[str]) -> dict[str, int]:
        """Возвращает соответствие "имя столбца -> индекс" для строки заголовков."""

        mapping: dict[str, int] = {}
        for index, header in enumerate(headers):
            key = header.casefold()
            if key not in mapping:
                mapping[key] = index
        return mapping

    def collect_target_columns(
        self, header_mapping: dict[str, int]
    ) -> list[tuple[str, int]]:
        """Собирает индексы требуемых столбцов, присутствующих в таблице."""

        collected: list[tuple[str, int]] = []
        for column_name in self._target_columns:
            lookup = column_name.casefold()
            if lookup in header_mapping:
                collected.append((column_name, header_mapping[lookup]))
        return collected

    def locate_header_row(
        self, sheet: Worksheet, criteria: FilterCriteria
    ) -> tuple[int, list[str]]:
        """Находит строку заголовков, где присутствует столбец для фильтрации."""

        normalized_lookup = criteria.normalized_column()
        fallback: tuple[int, list[str]] | None = None

        for row_index, row in enumerate(
            sheet.iter_rows(values_only=True), start=1
        ):
            headers = [normalize(value) for value in row]
            non_empty = sum(1 for value in headers if value)
            if not non_empty:
                continue

            header_mapping = self.build_header_mapping(headers)
            if normalized_lookup in header_mapping:
                return row_index, headers

            if fallback is None or non_empty > fallback[0]:
                fallback = (non_empty, headers)

        available = [value for value in (fallback[1] if fallback else []) if value]
        raise ExcelProcessingError(
            "Столбец для фильтрации не найден. Доступные столбцы: "
            + ", ".join(available)
        )

    def filter_rows(
        self,
        sheet: Worksheet,
        headers: tuple[str],
        criteria: FilterCriteria,
        data_start_row: int = 2,
    ) -> tuple[list[tuple[str, int]], list[list[object]]]:
        """Фильтрует строки по критерию и возвращает выбранные столбцы и данные."""

        header_mapping = self.build_header_mapping(headers)
        column_key = criteria.normalized_column()
        if column_key not in header_mapping:
            raise ExcelProcessingError(
                "Столбец для фильтрации не найден."
            )

        target_columns = self.collect_target_columns(header_mapping)
        if not target_columns:
            raise ExcelProcessingError(
                "Ни один из требуемых столбцов не найден."
            )

        filter_index = header_mapping[column_key]
        target_rows: list[list[object]] = []
        goal_value = criteria.normalized_value()

        for row in sheet.iter_rows(min_row=data_start_row, values_only=True):
            cell_value = row[filter_index] if filter_index < len(row) else None
            if normalize(cell_value, casefold=True) == goal_value:
                target_rows.append(
                    [
                        row[index] if index < len(row) else None
                        for _, index in target_columns
                    ]
                )
        return target_columns, target_rows

    def write_dataset(
        self,
        target_columns: tuple[tuple[str, int]],
        rows: list[tuple[object]],
        destination: Path,
    ) -> int:
        """Создаёт Excel-файл с выбранными столбцами и отфильтрованными строками."""

        workbook = Workbook()
        try:
            sheet = workbook.active
            sheet.title = "Результат"
            sheet.append([col for col, _ in target_columns])
            count = 0
            for data_row in rows:
                sheet.append(list(data_row))
                count += 1
            workbook.save(destination)
        finally:
            workbook.close()
        return count

    def process(self, params: ProcessParams) -> int:
        """Выполняет полный цикл фильтрации и записи результата."""

        params.validate()
        workbook = load_workbook(
            filename=params.source_path, read_only=True, data_only=True
        )
        try:
            sheet = workbook.active
            header_row_index, headers = self.locate_header_row(
                sheet, params.criteria
            )
            kept_columns, filtered_rows = self.filter_rows(
                sheet,
                headers,
                params.criteria,
                data_start_row=header_row_index + 1,
            )
        finally:
            workbook.close()

        return self.write_dataset(
            kept_columns, filtered_rows, params.destination_path
        )


def build_cli_parser() -> argparse.ArgumentParser:
    """Создаёт парсер аргументов командной строки."""

    parser = argparse.ArgumentParser(description="Фильтрация Excel-файлов")
    parser.add_argument(
        "-s",
        "--source",
        required=True,
        help="Путь к входному .xlsx",
    )
    parser.add_argument(
        "-d",
        "--destination",
        required=True,
        help="Путь для сохранения результата .xlsx",
    )
    parser.add_argument(
        "-c",
        "--column",
        required=True,
        help="Название столбца для фильтра",
    )
    parser.add_argument(
        "-v",
        "--value",
        required=True,
        help="Значение для фильтра",
    )
    return parser


def run_cli(argv: list[str]) -> int:
    """Запускает фильтрацию на основе аргументов командной строки."""

    parser = build_cli_parser()
    args = parser.parse_args(argv)
    try:
        return ExcelProcessor().process(
            ProcessParams.from_strings(
                args.source, args.destination, args.column, args.value
            )
        )
    except ExcelProcessingError as exc:
        parser.error(str(exc))


def main(argv: list[str] | None = None) -> None:
    """Мейн функция - читает аргументы и выводит статус выполнения."""

    args = sys.argv[1:] if argv is None else list(argv)
    print(f"Готово: сохранено {run_cli(args)} строк")


if __name__ == "__main__":
    main()
