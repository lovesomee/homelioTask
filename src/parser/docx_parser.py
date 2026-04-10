"""
DOCX Parser — извлекает параграфы и таблицы из DOCX файлов.
Не зависит от структуры конкретного документа.
"""
from dataclasses import dataclass, field
from pathlib import Path

from docx import Document
from docx.table import Table


@dataclass
class ParsedTable:
    """Таблица из DOCX. rows — список строк, каждая строка — список текстов ячеек."""
    rows: list[list[str]] = field(default_factory=list)

    def is_key_value(self) -> bool:
        """True если таблица похожа на key-value (2 колонки, нет явной шапки с данными)."""
        return all(len(row) == 2 for row in self.rows if row)

    def as_key_value(self) -> dict[str, str]:
        """Возвращает dict {левая ячейка: правая ячейка} для key-value таблиц."""
        result = {}
        for row in self.rows:
            if len(row) >= 2:
                key = row[0].strip()
                value = row[1].strip()
                if key:
                    result[key] = value
        return result

    def header_row(self) -> list[str]:
        """Первая строка как список заголовков."""
        if self.rows:
            return [cell.strip() for cell in self.rows[0]]
        return []

    def data_rows_as_dicts(self) -> list[dict[str, str]]:
        """Строки данных (начиная со второй) как список dict {заголовок: значение}."""
        headers = self.header_row()
        result = []
        for row in self.rows[1:]:
            if any(cell.strip() for cell in row):
                row_dict = {}
                for i, cell in enumerate(row):
                    if i < len(headers):
                        row_dict[headers[i]] = cell.strip()
                result.append(row_dict)
        return result


@dataclass
class ParsedDocument:
    """Результат парсинга одного DOCX файла."""
    source_path: str
    paragraphs: list[str] = field(default_factory=list)
    tables: list[ParsedTable] = field(default_factory=list)

    def all_text(self) -> str:
        """Весь текст документа одной строкой — для поиска по ключевым словам."""
        return "\n".join(self.paragraphs)


def _cell_text(cell) -> str:
    """Извлекает текст из ячейки таблицы, объединяя все параграфы."""
    return " ".join(p.text.strip() for p in cell.paragraphs if p.text.strip())


def _extract_table(table: Table) -> ParsedTable:
    parsed = ParsedTable()
    for row in table.rows:
        cells = [_cell_text(cell) for cell in row.cells]
        # Убираем строки где все ячейки пустые
        if any(c.strip() for c in cells):
            # Убираем дублирование объединённых ячеек (merged cells повторяют текст)
            deduplicated = []
            prev = object()
            for c in cells:
                if c != prev:
                    deduplicated.append(c)
                    prev = c
            parsed.rows.append(deduplicated)
    return parsed


def parse_docx(path: str | Path) -> ParsedDocument:
    """Основная функция парсинга. Возвращает ParsedDocument."""
    doc = Document(str(path))
    parsed = ParsedDocument(source_path=str(path))

    for para in doc.paragraphs:
        text = para.text.strip()
        if text:
            parsed.paragraphs.append(text)

    for table in doc.tables:
        parsed.tables.append(_extract_table(table))

    return parsed
