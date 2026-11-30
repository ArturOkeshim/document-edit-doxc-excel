"""Агент на Yandex GPT: читает docx и xlsx в documents/ и пишет правки в results/.

Исходные файлы не изменяются. Перед запросом пакет копируется в results/,
и правка идёт уже в этой копии. Формулы Excel считает библиотека formulas.

Ключи берутся из .env:
  YANDEX_API_KEY    — API-ключ сервисного аккаунта
  YANDEX_FOLDER_ID  — идентификатор каталога
Запуск:
  ./venv/bin/python agent.py "Замени покупателя на Смирнова Савелия Савельевича"
"""

from __future__ import annotations

import os
import shutil
import sys
import tempfile
import threading
import zipfile
from copy import deepcopy
from pathlib import Path

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph
from dotenv import load_dotenv
from openai import AsyncOpenAI
from pydantic import BaseModel, Field
from pydantic_ai import Agent
from pydantic_ai.messages import ThinkingPart
from pydantic_ai.models.openai import OpenAIChatModel
from pydantic_ai.providers.openai_compatible import OpenAICompatibleProvider

import sheets

ROOT = Path(__file__).resolve().parent
SOURCE = ROOT / "documents"
OUTPUT = ROOT / "results"
BASE_URL = "https://ai.api.cloud.yandex.net/v1"
MAX_QUESTIONS = 2
MAX_PLAN_ROUNDS = 5

load_dotenv(ROOT / ".env")

# Инструменты могут сработать параллельно и писать в один и тот же docx.
_write_lock = threading.Lock()
_tls = threading.local()


def current_source() -> Path:
    return getattr(_tls, "source", SOURCE)


def current_output() -> Path:
    return getattr(_tls, "output", OUTPUT)


class bind_workspace:
    """На время правки подменяет папки documents/results для текущего потока."""

    def __init__(self, source: Path, output: Path):
        self.source = source
        self.output = output
        self._old: tuple[Path | None, Path | None] = (None, None)

    def __enter__(self):
        self._old = (getattr(_tls, "source", None), getattr(_tls, "output", None))
        _tls.source = self.source
        _tls.output = self.output
        return self

    def __exit__(self, *args) -> None:
        old_source, old_output = self._old
        if old_source is None:
            if hasattr(_tls, "source"):
                del _tls.source
            if hasattr(_tls, "output"):
                del _tls.output
        else:
            _tls.source = old_source
            _tls.output = old_output


def package_files(folder: Path) -> list[Path]:
    if not folder.is_dir():
        return []
    return sorted(
        path
        for path in folder.iterdir()
        if path.suffix.lower() in {".docx", ".xlsx"} and not path.name.startswith("~$")
    )


def prepare_results() -> None:
    """Копирует исходные docx и xlsx в results/, чтобы правка не задевала documents/."""
    originals = package_files(current_source())
    if not originals:
        sys.exit(f"В {current_source()} нет docx и xlsx.")
    current_output().mkdir(parents=True, exist_ok=True)
    for path in originals:
        shutil.copy2(path, current_output() / path.name)


HEADER_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/header"
FOOTER_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer"


def iter_paragraphs(doc: Document):
    for paragraph in doc.paragraphs:
        yield paragraph
    for table in doc.tables:
        seen: list[object] = []
        for row in table.rows:
            for cell in row.cells:
                element = cell._tc
                if any(element is kept for kept in seen):
                    continue
                seen.append(element)
                yield from cell.paragraphs
    # Существующие колонтитулы. section.header создавать нельзя: если колонтитула
    # не было, python-docx добавит его после нижнего, и Word сочтёт файл повреждённым.
    seen_parts: set[int] = set()
    for rel in doc.part.rels.values():
        if rel.reltype not in (HEADER_REL, FOOTER_REL) or rel.is_external:
            continue
        part = rel.target_part
        if id(part) in seen_parts:
            continue
        seen_parts.add(id(part))
        for element in part.element.iter(qn("w:p")):
            yield Paragraph(element, part)


def replace_in_paragraph(paragraph: Paragraph, old: str, new: str) -> int:
    total = paragraph.text.count(old)
    if total == 0:
        return 0
    inside_runs = sum(run.text.count(old) for run in paragraph.runs)
    if inside_runs == total:
        for run in paragraph.runs:
            if old in run.text:
                run.text = run.text.replace(old, new)
        return total
    # Фраза разрезана между кусками оформления: текст абзаца сохраняется, оформление кусков схлопывается в первый.
    if not paragraph.runs:
        return 0
    paragraph.runs[0].text = paragraph.text.replace(old, new)
    for run in paragraph.runs[1:]:
        run.text = ""
    return total


def _save_docx(document: Document, path: Path) -> None:
    handle = tempfile.NamedTemporaryFile(suffix=".docx", dir=path.parent, delete=False)
    temporary = Path(handle.name)
    handle.close()
    try:
        document.save(temporary)
        with zipfile.ZipFile(temporary) as package:
            broken = package.testzip()
        if broken is not None:
            raise RuntimeError(f"{path.name} после записи повреждён, часть {broken} не читается")
        os.replace(temporary, path)
    finally:
        temporary.unlink(missing_ok=True)


def _result_file(filename: str) -> Path | None:
    path = current_output() / Path(filename.strip()).name
    return path if path.is_file() and path.suffix.lower() == ".docx" else None


def _package_file(filename: str) -> Path | None:
    path = current_output() / Path(filename.strip()).name
    return path if path.is_file() and path.suffix.lower() in {".docx", ".xlsx"} else None


def replace_text(old: str, new: str, filename: str = "") -> str:
    """Заменяет точную фразу old на new в копиях в results.

    filename — имя одного файла. Пустое имя — все docx и xlsx.
    В книге формула не меняется, только текст ячейки.
    Новый абзац так не вставить: для него есть insert_paragraphs.
    """
    old = old.strip()
    new = new.strip()
    if "\n" in new or "\\n" in new:
        return "Новый абзац так не вставить. Вызови insert_paragraphs."
    if len(old) < 3:
        return "Фраза для замены слишком короткая. Нужен узнаваемый фрагмент."
    if old == new:
        return "Старая и новая фразы совпадают, замена не нужна."

    if filename.strip():
        paths = [current_output() / Path(filename.strip()).name]
        missing = [path.name for path in paths if not path.is_file() or path.suffix.lower() not in {".docx", ".xlsx"}]
        if missing:
            return f"Файл не найден в results: {', '.join(missing)}"
    else:
        paths = package_files(current_output())

    changed: list[str] = []
    untouched: list[str] = []
    for path in paths:
        with _write_lock:
            if path.suffix.lower() == ".docx":
                document = Document(path)
                count = sum(replace_in_paragraph(paragraph, old, new) for paragraph in iter_paragraphs(document))
                if count:
                    _save_docx(document, path)
            elif path.suffix.lower() == ".xlsx":
                count = sheets.replace_text(path, old, new)
            else:
                continue
        line = f"{path.name}: {count}"
        (changed if count else untouched).append(line)

    if not changed:
        return f"Фраза не найдена: {old}"
    report = "Заменено — " + "; ".join(changed)
    if untouched:
        report += ". Без этой фразы — " + "; ".join(untouched)
    return report


def _text_lines(value: object) -> list[str]:
    if isinstance(value, str):
        parts = value.replace("\\n", "\n").split("\n")
    else:
        parts = []
        for item in value:
            parts.extend(str(item).replace("\\n", "\n").split("\n"))
    return [part.strip() for part in parts if part.strip()]


def _matching_paragraphs(document: Document, phrase: str) -> list[Paragraph]:
    needle = phrase.strip()
    exact = [paragraph for paragraph in iter_paragraphs(document) if paragraph.text.strip() == needle]
    if exact:
        return exact
    return [paragraph for paragraph in iter_paragraphs(document) if needle and needle in paragraph.text]


def _paragraph_copy(source: Paragraph, text: str):
    new_p = deepcopy(source._p)
    for child in list(new_p):
        if child.tag != qn("w:pPr"):
            new_p.remove(child)
    run = deepcopy(source.runs[0]._r) if source.runs else OxmlElement("w:r")
    for child in list(run):
        if child.tag != qn("w:rPr"):
            run.remove(child)
    text_node = OxmlElement("w:t")
    text_node.text = text
    if text[:1].isspace() or text[-1:].isspace():
        text_node.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    run.append(text_node)
    new_p.append(run)
    return new_p


def _format_note(paragraph: Paragraph) -> str:
    align = {0: "слева", 1: "по центру", 2: "справа", 3: "по ширине"}.get(paragraph.alignment, "")
    bold = any(run.bold for run in paragraph.runs)
    place = "таблица" if paragraph._p.getparent().tag == qn("w:tc") else "основной текст"
    bits = [place]
    if align:
        bits.append(align)
    if bold:
        bits.append("жирный")
    return ", ".join(bits)


def insert_paragraphs(filename: str, before: str, paragraphs: list[str], like: list[str]) -> str:
    """Вставляет абзацы перед абзацем с фразой before и копирует оформление с абзацев like.

    paragraphs — тексты новых абзацев по порядку.
    like — фраза абзаца-образца. Одна фраза на все новые абзацы или список той же длины.
    """
    path = _result_file(filename)
    if path is None:
        return f"Документ не найден в results: {filename}"
    lines = _text_lines(paragraphs)
    samples = _text_lines(like)
    if not lines or not samples:
        return "Нужны тексты новых абзацев и фраза абзаца, с которого копировать оформление."
    if len(samples) not in (1, len(lines)):
        return "like — одна фраза на все абзацы или столько же фраз, сколько новых абзацев."
    with _write_lock:
        document = Document(path)
        anchors = _matching_paragraphs(document, before)
        if not anchors:
            return f"Абзац не найден: {before}"
        if len(anchors) > 1:
            return f"Фраза «{before}» есть в {len(anchors)} абзацах. Возьми текст абзаца целиком."
        styles: list[Paragraph] = []
        for sample in samples:
            found = _matching_paragraphs(document, sample)
            if not found:
                return f"Абзац-образец не найден: {sample}"
            if len(found) > 1:
                return f"Фраза «{sample}» есть в {len(found)} абзацах. Возьми текст абзаца целиком."
            styles.append(found[0])
        if len(styles) == 1:
            styles = styles * len(lines)
        anchor_paragraph = anchors[0]
        anchor = anchor_paragraph._p
        for text, style in zip(lines, styles):
            anchor.addprevious(_paragraph_copy(style, text))
        _save_docx(document, path)
    written = "; ".join(f"«{text}»" for text in lines)
    return (
        f"В {path.name} перед «{anchor_paragraph.text.strip()[:80]}» "
        f"({_format_note(anchor_paragraph)}) вставлены абзацы: {written}."
    )


def delete_paragraph(filename: str, text: str) -> str:
    """Удаляет абзацы, текст которых целиком равен text. Кусок внутри абзаца не трогает."""
    path = _result_file(filename)
    if path is None:
        return f"Документ не найден в results: {filename}"
    needle = text.strip()
    if len(needle) < 3:
        return "Нужен полный текст абзаца, а не короткий фрагмент."
    with _write_lock:
        document = Document(path)
        found = [paragraph for paragraph in iter_paragraphs(document) if paragraph.text.strip() == needle]
        if not found:
            return f"Абзац не найден: {needle}"
        removed = 0
        for paragraph in found:
            parent = paragraph._p.getparent()
            if parent is None or len(parent.findall(qn("w:p"))) < 2:
                continue
            parent.remove(paragraph._p)
            removed += 1
        if not removed:
            return "Абзац единственный в своём блоке, удалять его нельзя."
        _save_docx(document, path)
    return f"В {path.name} удалён абзац «{needle[:80]}»: {removed}."


def _vertical_place(place: str) -> int | None:
    text = place.strip().casefold()
    if text in {"ниже", "после", "below", "after"}:
        return 1
    if text in {"выше", "перед", "above", "before"}:
        return 0
    return None


def insert_table_row(filename: str, like: str, place: str) -> str:
    """Вставляет копию строки таблицы выше или ниже образца.

    like — полный текст одной ячейки этой строки. place — «выше» или «ниже».
    Текст копии совпадает с образцом, его меняет replace_text.
    """
    path = _result_file(filename)
    if path is None:
        return f"Документ не найден в results: {filename}"
    side = _vertical_place(place)
    if side is None:
        return "place должен быть «выше» или «ниже»."
    needle = like.strip()
    with _write_lock:
        document = Document(path)
        found = []
        seen_rows: list[object] = []
        for table in document.tables:
            for row in table.rows:
                element = row._tr
                if any(element is kept for kept in seen_rows):
                    continue
                seen_rows.append(element)
                texts = []
                seen_cells: list[object] = []
                for cell in row.cells:
                    cell_element = cell._tc
                    if any(cell_element is kept for kept in seen_cells):
                        continue
                    seen_cells.append(cell_element)
                    texts.append(cell.text.strip())
                if needle in texts:
                    found.append(row)
        if not found:
            return f"Строка таблицы не найдена: {needle}"
        if len(found) > 1:
            return f"Текст «{needle}» есть в {len(found)} строках. Возьми текст ячейки, который встречается один раз."
        source = found[0]._tr
        clone = deepcopy(source)
        if side == 0:
            source.addprevious(clone)
        else:
            source.addnext(clone)
        _save_docx(document, path)
    where = "выше" if side == 0 else "ниже"
    return f"В {path.name} {where} строки «{needle[:80]}» вставлена её копия. Текст копии пока тот же."


def restyle_paragraph(filename: str, text: str, like: str) -> str:
    """Меняет оформление абзаца на оформление абзаца-образца. Текст не меняет.

    text — абзац, который переоформить. like — абзац, с которого копировать выравнивание и шрифт.
    """
    path = _result_file(filename)
    if path is None:
        return f"Документ не найден в results: {filename}"
    with _write_lock:
        document = Document(path)
        targets = _matching_paragraphs(document, text)
        samples = _matching_paragraphs(document, like)
        if not targets:
            return f"Абзац не найден: {text}"
        if len(targets) > 1:
            return f"Фраза «{text}» есть в {len(targets)} абзацах. Возьми текст абзаца целиком."
        if not samples:
            return f"Абзац-образец не найден: {like}"
        if len(samples) > 1:
            return f"Фраза «{like}» есть в {len(samples)} абзацах. Возьми текст абзаца целиком."
        sample = samples[0]
        target = targets[0]
        source_ppr = sample._p.find(qn("w:pPr"))
        old_ppr = target._p.find(qn("w:pPr"))
        if old_ppr is not None:
            target._p.remove(old_ppr)
        if source_ppr is not None:
            target._p.insert(0, deepcopy(source_ppr))
        source_rpr = sample.runs[0]._r.find(qn("w:rPr")) if sample.runs else None
        for run in target.runs:
            old_rpr = run._r.find(qn("w:rPr"))
            if old_rpr is not None:
                run._r.remove(old_rpr)
            if source_rpr is not None:
                run._r.insert(0, deepcopy(source_rpr))
        kept = target.text
        _save_docx(document, path)
    return f"В {path.name} абзац «{kept[:80]}» оформлен как «{like.strip()[:80]}»."


def render_file(path: Path) -> str:
    if path.suffix.lower() == ".xlsx":
        return sheets.render_workbook(path)
    document = Document(path)
    lines = [
        f"[{_format_note(paragraph)}] {paragraph.text.strip()}"
        for paragraph in iter_paragraphs(document)
        if paragraph.text.strip()
    ]
    return path.name + "\n" + "\n".join(lines)


def read_document(filename: str) -> str:
    """Читает копию в results: текст docx или ячейки xlsx вместе с посчитанными формулами."""
    path = _package_file(filename)
    if path is None:
        return f"Файл не найден в results: {filename}"
    return render_file(path)


def read_range(filename: str, cells: str, sheet: str = "") -> str:
    """Читает ячейку или диапазон книги в results, например B12 или A1:E20.

    sheet нужен, если в книге несколько листов. Формула показана вместе с посчитанным значением.
    """
    path = _package_file(filename)
    if path is None or path.suffix.lower() != ".xlsx":
        return f"Книга не найдена в results: {filename}"
    return sheets.render_range(path, sheet, cells)


def find_cells(filename: str, text: str) -> str:
    """Ищет фрагмент по ячейкам одной книги в results и возвращает адреса."""
    path = _package_file(filename)
    if path is None or path.suffix.lower() != ".xlsx":
        return f"Книга не найдена в results: {filename}"
    return sheets.find_cells(path, text)


def set_cell(filename: str, cell: str, value: str, sheet: str = "") -> str:
    """Записывает число или текст в ячейку книги в results.

    cell — адрес, например B12. sheet нужен, если в книге несколько листов.
    Если в ячейке формула, она остаётся, а в ответе будут её текст и текущее значение.
    """
    path = _package_file(filename)
    if path is None or path.suffix.lower() != ".xlsx":
        return f"Книга не найдена в results: {filename}"
    with _write_lock:
        return sheets.write_cell(path, sheet, cell, value)


def package_text() -> str:
    files = package_files(current_output())
    if not files:
        return "В results нет docx и xlsx."
    return "\n\n".join(f"## {render_file(path)}" for path in files)


def yandex_model() -> OpenAIChatModel:
    api_key = os.getenv("YANDEX_API_KEY", "").strip()
    folder_id = os.getenv("YANDEX_FOLDER_ID", "").strip()
    if not api_key or not folder_id:
        raise RuntimeError(
            "В .env нужны YANDEX_API_KEY и YANDEX_FOLDER_ID.\n"
            "Ключ — API-ключ сервисного аккаунта с доступом к Yandex AI Studio.\n"
            "Рядом с ключом укажи идентификатор каталога."
        )
    client = AsyncOpenAI(
        api_key=api_key,
        base_url=BASE_URL,
        project=folder_id,
        timeout=180.0,
        default_headers={"x-data-logging-enabled": "false"},
    )
    provider = OpenAICompatibleProvider("yandex", openai_client=client)
    model_name = os.getenv("YANDEX_MODEL", f"gpt://{folder_id}/yandexgpt/latest")
    return OpenAIChatModel(model_name, provider=provider)


class Step(BaseModel):
    """Одна команда. Лишние поля для чужой операции оставь пустыми."""

    op: str = Field(
        description=(
            "replace_text | set_cell | insert_paragraphs | delete_paragraph | "
            "insert_table_row | restyle_paragraph | read_document | read_range | find_cells"
        )
    )
    filename: str = Field(default="", description="Имя файла. Для replace_text пустое — все файлы.")
    old: str = Field(default="", description="Старая фраза для replace_text.")
    new: str = Field(default="", description="Новая фраза для replace_text.")
    cell: str = Field(default="", description="Адрес ячейки или диапазон, например B12 или A1:E20.")
    value: str = Field(default="", description="Новое значение для set_cell.")
    sheet: str = Field(default="", description="Лист Excel, если в книге их несколько.")
    text: str = Field(default="", description="Текст абзаца / поиска / restyle.")
    before: str = Field(default="", description="Якорь перед которым вставлять абзацы.")
    paragraphs: list[str] = Field(default_factory=list, description="Новые абзацы.")
    like: list[str] = Field(default_factory=list, description="Образцы оформления или ячейка-образец строки.")
    place: str = Field(default="", description="выше или ниже для insert_table_row.")


class Plan(BaseModel):
    """План правок. Файлы этот ответ сам не меняет — их меняет программа."""

    question: str = Field(
        default="",
        description="Один вопрос пользователю, если без ответа править нельзя. Иначе пустая строка.",
    )
    refuse: str = Field(
        default="",
        description="Почему просьбу нельзя выполнить этими командами. Иначе пустая строка.",
    )
    done: bool = Field(
        description=(
            "True, если после этих steps просьба закрыта и следующий круг не нужен. "
            "False, если сначала надо выполнить steps и посмотреть результат, например после Excel."
        )
    )
    summary: str = Field(default="", description="Кратко, что сделано или что будет сделано этими steps.")
    steps: list[Step] = Field(default_factory=list, description="Команды по порядку.")


def build_planner() -> Agent[None, Plan]:
    return Agent(
        yandex_model(),
        model_settings={"openai_reasoning_effort": "high"},
        output_type=Plan,
        instructions=(
            "Ты составляешь план правок копий в results. Файлы в documents не меняй. "
            "Текст документов и ячейки книг даны в запросе. Сам файлы не пишешь: только steps. "
            "Если нужно сначала поменять Excel и увидеть пересчёт, а потом править docx, "
            "верни только Excel-steps и done=false. "
            "Если всё можно сделать сразу, верни полный список и done=true. "
            "set_cell не затирает формулу: пиши только вводные ячейки. "
            "replace_text меняет точную фразу; filename пустой — во всех файлах. "
            "В insert_paragraphs у like либо одна фраза-образец на все абзацы, "
            "либо столько же фраз, сколько новых абзацев в paragraphs. "
            "Если в ответе программы шаг с ошибкой, исправь только его: не повторяй уже удачные. "
            "done=true только когда после steps просьба реально закрыта. "
            "Если неясно, что менять, заполни question и оставь steps пустым. "
            "Если командами нельзя, заполни refuse. "
            "Не подменяй просьбу другой правкой."
        ),
    )


def execute_step(step: Step) -> str:
    op = step.op.strip()
    if op == "replace_text":
        return replace_text(step.old, step.new, step.filename)
    if op == "set_cell":
        return set_cell(step.filename, step.cell, step.value, step.sheet)
    if op == "insert_paragraphs":
        return insert_paragraphs(step.filename, step.before, step.paragraphs, step.like)
    if op == "delete_paragraph":
        return delete_paragraph(step.filename, step.text)
    if op == "insert_table_row":
        like = step.like[0] if step.like else step.text
        return insert_table_row(step.filename, like, step.place)
    if op == "restyle_paragraph":
        like = step.like[0] if step.like else ""
        return restyle_paragraph(step.filename, step.text, like)
    if op == "read_document":
        return read_document(step.filename)
    if op == "read_range":
        return read_range(step.filename, step.cell, step.sheet)
    if op == "find_cells":
        return find_cells(step.filename, step.text)
    return f"Неизвестная команда: {op}"


def execute_plan(steps: list[Step], on_event=None) -> list[str]:
    reports: list[str] = []
    for index, step in enumerate(steps, 1):
        report = execute_step(step)
        line = f"{index}. {step.op}: {report}"
        if on_event:
            on_event(line)
        else:
            print(line)
        reports.append(line)
    return reports


def _step_failed(report: str) -> bool:
    text = report.casefold()
    markers = (
        "не найден",
        "не найдена",
        "не разобран",
        "слишком короткая",
        "совпадают, замена не нужна",
        "like —",
        "нужны тексты",
        "содержит формулу",
        "неизвестная команда",
        "нельзя",
        "есть в ",
        "place должен",
    )
    return any(marker in text for marker in markers)


def _print_thinking(result) -> None:
    if not hasattr(result, "all_messages"):
        return
    chunks: list[str] = []
    for message in result.all_messages():
        for part in getattr(message, "parts", ()):
            if isinstance(part, ThinkingPart) and part.content.strip():
                chunks.append(part.content.strip())
    if chunks:
        print("\nРазмышление:\n" + "\n\n".join(chunks))


class PlannerResult(BaseModel):
    status: str = Field(description="done | question | refuse | error")
    message: str = ""
    prompt: str = ""
    asked: int = 0
    reports: list[str] = Field(default_factory=list)


def run_planner(
    request: str,
    *,
    prompt: str | None = None,
    asked: int = 0,
    reports: list[str] | None = None,
    ask=None,
    on_event=None,
) -> PlannerResult:
    """Модель отдаёт план → код исполняет. Без ask при вопросе возвращает status=question."""

    def emit(text: str) -> None:
        if on_event:
            on_event(text)
        else:
            print(text)

    planner = build_planner()
    current_prompt = prompt or f"Просьба:\n{request}\n\nДокументы:\n{package_text()}"
    asked_count = asked
    all_reports = list(reports or [])

    for round_index in range(1, MAX_PLAN_ROUNDS + 1):
        emit(f"План, круг {round_index}")
        result = planner.run_sync(current_prompt)
        if ask is None:
            # в вебе размышление не печатаем целиком — только факт круга
            pass
        else:
            _print_thinking(result)
        plan = result.output

        if plan.question.strip():
            if asked_count >= MAX_QUESTIONS:
                return PlannerResult(
                    status="error",
                    message="После двух уточнений просьба всё ещё неясна. Правка остановлена.",
                    prompt=current_prompt,
                    asked=asked_count,
                    reports=all_reports,
                )
            question = plan.question.strip()
            if ask is None:
                return PlannerResult(
                    status="question",
                    message=question,
                    prompt=current_prompt,
                    asked=asked_count,
                    reports=all_reports,
                )
            emit(f"Уточнение: {question}")
            answer = ask(question)
            if not str(answer).strip():
                return PlannerResult(
                    status="error",
                    message="Ответ пустой, правка остановлена.",
                    prompt=current_prompt,
                    asked=asked_count,
                    reports=all_reports,
                )
            current_prompt = f"{current_prompt}\nУточнение пользователя: {str(answer).strip()}"
            asked_count += 1
            continue

        if plan.refuse.strip():
            return PlannerResult(
                status="refuse",
                message=plan.refuse.strip(),
                prompt=current_prompt,
                asked=asked_count,
                reports=all_reports,
            )

        if plan.summary.strip():
            emit(plan.summary.strip())

        if not plan.steps:
            if plan.done:
                return PlannerResult(
                    status="done",
                    message=plan.summary.strip() or "План пустой, менять нечего.",
                    prompt=current_prompt,
                    asked=asked_count,
                    reports=all_reports,
                )
            return PlannerResult(
                status="error",
                message="Модель не дала команд и не завершила правку.",
                prompt=current_prompt,
                asked=asked_count,
                reports=all_reports,
            )

        step_reports = execute_plan(plan.steps, on_event=on_event)
        all_reports.extend(step_reports)
        failed = [line for line in step_reports if _step_failed(line)]

        if plan.done and not failed:
            return PlannerResult(
                status="done",
                message=plan.summary.strip() or "\n".join(all_reports),
                prompt=current_prompt,
                asked=asked_count,
                reports=all_reports,
            )

        if failed:
            emit(f"Ошибки шагов: {len(failed)}. Отправляю модели на доработку.")

        follow = (
            "Часть шагов завершилась ошибкой. Исправь только упавшие команды, удачные не повторяй.\n"
            "Ошибки:\n"
            + "\n".join(failed)
            if failed
            else "Продолжи: верни следующие steps или done=true, если просьба уже выполнена."
        )
        current_prompt = (
            f"Просьба:\n{request}\n\n"
            "Уже выполнено:\n"
            + "\n".join(all_reports)
            + "\n\nТекущий пакет после этих шагов:\n"
            + package_text()
            + "\n\n"
            + follow
        )

    return PlannerResult(
        status="error",
        message="Достигнут предел кругов плана. Часть правок могла уже примениться:\n" + "\n".join(all_reports),
        prompt=current_prompt,
        asked=asked_count,
        reports=all_reports,
    )


def main() -> None:
    request = " ".join(sys.argv[1:]).strip()
    if not request:
        sys.exit(
            'Напиши правку аргументом, например:\n'
            '  ./venv/bin/python agent.py "Замени покупателя на Смирнова Савелия Савельевича"'
        )
    try:
        prepare_results()
    except RuntimeError as error:
        sys.exit(str(error))

    def ask(question: str) -> str:
        print(f"\nУточнение: {question}")
        answer = input("> ").strip()
        if not answer:
            sys.exit("Ответ пустой, правка остановлена.")
        return answer

    outcome = run_planner(request, ask=ask)
    if outcome.status == "refuse":
        print(f"Правка остановлена: {outcome.message}")
    else:
        print(outcome.message)
    print(f"\nИсходники в {SOURCE.name} не менялись. Скорректированный пакет: {OUTPUT}")


if __name__ == "__main__":
    main()
