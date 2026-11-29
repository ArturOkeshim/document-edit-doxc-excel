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
from pydantic_ai import Agent
from pydantic_ai.exceptions import UsageLimitExceeded
from pydantic_ai.messages import ThinkingPart, ToolCallPart
from pydantic_ai.models.openai import OpenAIChatModel
from pydantic_ai.providers.openai_compatible import OpenAICompatibleProvider
from pydantic_ai.usage import UsageLimits

import sheets

ROOT = Path(__file__).resolve().parent
SOURCE = ROOT / "documents"
OUTPUT = ROOT / "results"
BASE_URL = "https://ai.api.cloud.yandex.net/v1"
MAX_QUESTIONS = 2

load_dotenv(ROOT / ".env")

# Инструменты могут сработать параллельно и писать в один и тот же docx.
_write_lock = threading.Lock()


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
    originals = package_files(SOURCE)
    if not originals:
        sys.exit(f"В {SOURCE} нет docx и xlsx.")
    OUTPUT.mkdir(parents=True, exist_ok=True)
    for path in originals:
        shutil.copy2(path, OUTPUT / path.name)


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
    path = OUTPUT / Path(filename.strip()).name
    return path if path.is_file() and path.suffix.lower() == ".docx" else None


def _package_file(filename: str) -> Path | None:
    path = OUTPUT / Path(filename.strip()).name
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
        paths = [OUTPUT / Path(filename.strip()).name]
        missing = [path.name for path in paths if not path.is_file() or path.suffix.lower() not in {".docx", ".xlsx"}]
        if missing:
            return f"Файл не найден в results: {', '.join(missing)}"
    else:
        paths = package_files(OUTPUT)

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


class EditorStop(BaseException):
    """Редактор отказался: просьбу нельзя выполнить имеющимися инструментами."""

    def __init__(self, reason: str):
        self.reason = reason
        super().__init__(reason)


_stop_reason: list[str] = []


def _take_refusal() -> str | None:
    if not _stop_reason:
        return None
    reason = _stop_reason[-1]
    _stop_reason.clear()
    return reason


def refuse(reason: str) -> str:
    """Останавливает правку, если просьбу нельзя сделать этими инструментами. Ничего не подменяет."""
    text = " ".join(reason.split())
    if len(text) < 12:
        return "Отказ слишком короткий. Напиши, какую часть просьбы сделать нельзя."
    _stop_reason.append(text)
    raise EditorStop(text)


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
    files = package_files(OUTPUT)
    if not files:
        return "В results нет docx и xlsx."
    return "\n\n".join(f"## {render_file(path)}" for path in files)


def yandex_model() -> OpenAIChatModel:
    api_key = os.getenv("YANDEX_API_KEY", "").strip()
    folder_id = os.getenv("YANDEX_FOLDER_ID", "").strip()
    if not api_key or not folder_id:
        sys.exit(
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


def build_agent() -> Agent:
    agent = Agent(
        yandex_model(),
        model_settings={"openai_reasoning_effort": "high"},
        instructions=(
            "Ты правишь копии docx и xlsx в папке results. Файлы в documents не меняй. "
            "Текст документов и ячейки книг приведены в запросе. Что менять, реши по просьбе и по этому тексту. "
            "Число или текст ячейки записывай через set_cell. Формулу этот инструмент не затирает. "
            "Если без ответа пользователя неясно, что менять или каким станет новое значение, "
            "задай один вопрос обычным текстом и не вызывай инструменты. "
            "Правку делай инструментами. Если так её сделать нельзя, вызови refuse и напиши, чего не хватает. "
            "Не заменяй просьбу другой, похожей правкой. "
            "В ответе перечисли, что изменено."
        ),
        output_type=str,
    )
    agent.tool_plain(read_document)
    agent.tool_plain(read_range)
    agent.tool_plain(find_cells)
    agent.tool_plain(set_cell)
    agent.tool_plain(replace_text)
    agent.tool_plain(insert_paragraphs)
    agent.tool_plain(delete_paragraph)
    agent.tool_plain(insert_table_row)
    agent.tool_plain(restyle_paragraph)
    agent.tool_plain(refuse)
    return agent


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


def _called_tool(result) -> bool:
    for message in result.all_messages():
        for part in getattr(message, "parts", ()):
            if isinstance(part, ToolCallPart):
                return True
    return False


def _editor_stop(error: BaseException) -> EditorStop | None:
    if isinstance(error, EditorStop):
        return error
    for nested in getattr(error, "exceptions", ()):
        found = _editor_stop(nested)
        if found is not None:
            return found
    return None


class _EditorNote:
    def __init__(self, text: str):
        self.output = text


def run_editor(agent: Agent, prompt: str):
    """Пока модель задаёт вопрос, спрашивает пользователя. После вызова инструментов останавливается."""
    asked = 0
    nudged = False
    _stop_reason.clear()
    limits = UsageLimits(request_limit=40)
    while True:
        try:
            result = agent.run_sync(prompt, usage_limits=limits)
        except UsageLimitExceeded:
            return _EditorNote("Редактор остановлен: слишком много шагов.")
        except BaseException as error:
            stop = _editor_stop(error)
            reason = _take_refusal()
            if stop is None and reason is None:
                raise
            return stop or EditorStop(reason or "")
        reason = _take_refusal()
        if reason:
            return EditorStop(reason)
        if _called_tool(result):
            return result
        text = str(result.output or "").strip()
        if text and asked < MAX_QUESTIONS:
            print(f"\nУточнение: {text}")
            answer = input("> ").strip()
            if not answer:
                sys.exit("Ответ пустой, правка остановлена.")
            prompt = f"{prompt}\nУточнение пользователя: {answer}"
            asked += 1
            continue
        if not nudged:
            nudged = True
            prompt += "\n\nПредыдущий ответ ничего не изменил. Если просьба ясна, вызови инструменты и внеси правку."
            continue
        return result


def main() -> None:
    request = " ".join(sys.argv[1:]).strip()
    if not request:
        sys.exit(
            'Напиши правку аргументом, например:\n'
            '  ./venv/bin/python agent.py "Замени покупателя на Смирнова Савелия Савельевича"'
        )
    prepare_results()
    prompt = f"Просьба:\n{request}\n\nДокументы:\n{package_text()}"
    result = run_editor(build_agent(), prompt)
    if isinstance(result, EditorStop):
        print(f"\nПравка остановлена: {result.reason}")
    else:
        _print_thinking(result)
        print(result.output)
    print(f"\nИсходники в {SOURCE.name} не менялись. Скорректированный пакет: {OUTPUT}")


if __name__ == "__main__":
    main()
