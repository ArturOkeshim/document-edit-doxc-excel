"""Чтение и запись xlsx. Формулы считает библиотека formulas, не этот файл."""

from __future__ import annotations

import os
import re
from pathlib import Path

os.environ.setdefault("TQDM_DISABLE", "1")

from openpyxl import load_workbook

import formulas

CELL_LIMIT = 400
_CELL_KEY = re.compile(r"\](?P<sheet>[^']*)'!(?P<cell>\$?[A-Z]{1,3}\$?\d+)$", re.I)


def _plain(value: object) -> object:
    if isinstance(value, list):
        if value and isinstance(value[0], list) and value[0]:
            return _plain(value[0][0])
        return ""
    if hasattr(value, "item") and not isinstance(value, (str, bytes)):
        try:
            return value.item()
        except Exception:
            return value
    return value


def _cell_id(cell: str) -> str:
    return cell.replace("$", "").upper()


def calculated(path: Path) -> tuple[dict[tuple[str, str], object], str]:
    """Значения ячеек после пересчёта. Второй элемент — текст ошибки, если посчитать не вышло."""
    try:
        solution = formulas.ExcelModel().loads(str(path)).finish().calculate()
    except Exception as error:
        return {}, str(error)
    values: dict[tuple[str, str], object] = {}
    for key, item in solution.items():
        match = _CELL_KEY.search(str(key))
        if match is None:
            continue
        raw = item.value if hasattr(item, "value") else item
        values[(match.group("sheet").casefold(), _cell_id(match.group("cell")))] = _plain(raw)
    return values, ""


def _shown(value: object, number_format: str) -> str:
    if isinstance(value, bool) or value is None:
        return "" if value is None else str(value)
    if isinstance(value, float) and "%" in number_format:
        return f"{value * 100:.2f}%"
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    if isinstance(value, float):
        return f"{value:.4f}".rstrip("0").rstrip(".")
    return str(value).replace("\n", " ")


def _lookup(values: dict[tuple[str, str], object], sheet: str, cell: str) -> object:
    return values.get((sheet.casefold(), _cell_id(cell)))


def _cell_line(cell, values: dict[tuple[str, str], object], sheet: str) -> str:
    stored = cell.value
    if isinstance(stored, str) and stored.startswith("="):
        current = _lookup(values, sheet, cell.coordinate)
        shown = _shown(current, cell.number_format or "") if current is not None else "не посчитано"
        return f"{cell.coordinate} {stored} → {shown}"
    return f"{cell.coordinate}={_shown(stored, cell.number_format or '')}"


def _sheet_rows(sheet, values: dict[tuple[str, str], object]) -> list[str]:
    lines: list[str] = []
    for row in sheet.iter_rows():
        parts = [_cell_line(cell, values, sheet.title) for cell in row if cell.value not in (None, "")]
        if parts:
            lines.append(" | ".join(parts))
    return lines


def render_workbook(path: Path) -> str:
    values, error = calculated(path)
    workbook = load_workbook(path)
    blocks: list[str] = [path.name]
    if error:
        blocks.append(f"Формулы не посчитались: {error}")
    for sheet in workbook.worksheets:
        rows = _sheet_rows(sheet, values)
        count = sum(cell.value not in (None, "") for row in sheet.iter_rows() for cell in row)
        header = f"Лист «{sheet.title}»"
        if count > CELL_LIMIT:
            shown = "\n".join(rows[:40])
            blocks.append(
                f"{header}, {count} ячеек. Ниже начало листа.\n{shown}\n"
                "Остальное читай через read_range или find_cells."
            )
            continue
        blocks.append(header + "\n" + "\n".join(rows))
    return "\n".join(blocks)


def render_range(path: Path, sheet_name: str, cells: str) -> str:
    workbook = load_workbook(path)
    sheet = _find_sheet(workbook, sheet_name)
    if isinstance(sheet, str):
        return sheet
    values, error = calculated(path)
    try:
        target = sheet[cells.replace("$", "")]
    except (ValueError, AttributeError):
        return f"Диапазон не разобран: {cells}"
    rows = target if isinstance(target, tuple) else ((target,),)
    lines = []
    seen = 0
    for row in rows:
        parts = [_cell_line(cell, values, sheet.title) for cell in row if cell.value not in (None, "")]
        if parts:
            lines.append(" | ".join(parts))
        seen += len(row)
        if seen >= 200:
            lines.append("…диапазон обрезан")
            break
    note = f"\nФормулы не посчитались: {error}" if error else ""
    return f"{path.name} / {sheet.title}\n" + ("\n".join(lines) or "В диапазоне пусто.") + note


def find_cells(path: Path, text: str) -> str:
    needle = text.strip().casefold()
    if len(needle) < 2:
        return "Нужен фрагмент хотя бы из двух символов."
    values, _error = calculated(path)
    workbook = load_workbook(path)
    hits: list[str] = []
    for sheet in workbook.worksheets:
        for row in sheet.iter_rows():
            for cell in row:
                if cell.value in (None, ""):
                    continue
                stored = str(cell.value)
                current = _lookup(values, sheet.title, cell.coordinate)
                shown = _shown(current, cell.number_format or "") if current is not None else ""
                if needle in stored.casefold() or needle in shown.casefold():
                    hits.append(f"{path.name} {sheet.title}!{cell.coordinate}: {_cell_line(cell, values, sheet.title)}")
                    if len(hits) >= 30:
                        return "\n".join(hits) + "\n…есть ещё совпадения"
    return "\n".join(hits) if hits else f"Не найдено: {text}"


def _find_sheet(workbook, name: str):
    title = name.strip()
    if title:
        for sheet in workbook.worksheets:
            if sheet.title.casefold() == title.casefold():
                return sheet
        names = ", ".join(sheet.title for sheet in workbook.worksheets)
        return f"Лист не найден: {title}. Листы: {names}"
    if len(workbook.worksheets) == 1:
        return workbook.worksheets[0]
    names = ", ".join(sheet.title for sheet in workbook.worksheets)
    return f"В книге несколько листов. Укажи sheet: {names}"


def _stored_value(text: str) -> object:
    compact = text.strip().replace(" ", "").replace(",", ".")
    if re.fullmatch(r"-?\d+", compact):
        return int(compact)
    if re.fullmatch(r"-?\d+\.\d+", compact):
        return float(compact)
    return text.strip()


def write_cell(path: Path, sheet_name: str, cell: str, value: str) -> str:
    address = _cell_id(cell)
    if not re.fullmatch(r"[A-Z]{1,3}\d+", address):
        return f"Адрес ячейки не разобран: {cell}"
    before, _error = calculated(path)
    workbook = load_workbook(path)
    sheet = _find_sheet(workbook, sheet_name)
    if isinstance(sheet, str):
        return sheet
    target = sheet[address]
    if isinstance(target.value, str) and target.value.startswith("="):
        current = _lookup(before, sheet.title, address)
        shown = _shown(current, target.number_format or "") if current is not None else "не посчитано"
        return (
            f"{sheet.title}!{address} содержит формулу {target.value}. Сейчас {shown}. "
            "Формула не затёрлась. Запиши число в ячейку, от которой она считается."
        )
    target.value = _stored_value(value)
    workbook.save(path)
    after, error = calculated(path)
    changes = _value_changes(path, before, after)
    report = f"В {path.name} {sheet.title}!{address} теперь {target.value}."
    if error:
        report += f" Формулы после записи не посчитались: {error}"
    elif changes:
        report += "\nПересчёт:\n" + "\n".join(changes)
    return report


def _value_changes(path: Path, before: dict, after: dict) -> list[str]:
    workbook = load_workbook(path)
    lines: list[str] = []
    for sheet in workbook.worksheets:
        for row in sheet.iter_rows():
            for cell in row:
                if not (isinstance(cell.value, str) and cell.value.startswith("=")):
                    continue
                key = (sheet.title.casefold(), _cell_id(cell.coordinate))
                old = before.get(key)
                new = after.get(key)
                if old == new:
                    continue
                lines.append(
                    f"{sheet.title}!{cell.coordinate}: {_shown(old, cell.number_format or '')} → {_shown(new, cell.number_format or '')}"
                )
                if len(lines) >= 30:
                    return lines
    return lines


def replace_text(path: Path, old: str, new: str) -> int:
    workbook = load_workbook(path)
    count = 0
    for sheet in workbook.worksheets:
        for row in sheet.iter_rows():
            for cell in row:
                value = cell.value
                if isinstance(value, str) and not value.startswith("=") and old in value:
                    count += value.count(old)
                    cell.value = value.replace(old, new)
    if count:
        workbook.save(path)
    return count
