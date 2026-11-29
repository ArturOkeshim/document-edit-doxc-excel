"""Пересчёт формул в книгах пакета и пропись суммы для договора.

Формулы этих файлов — арифметика и IF, IFERROR, OR, AND, NOT, ISNUMBER.
Excel сам файл не пересчитывает, поэтому значения считает этот модуль.
"""

from __future__ import annotations

import re
from dataclasses import dataclass
from pathlib import Path



class ExcelError(Exception):
    """Деление на ноль или ссылка, которую нельзя посчитать."""


@dataclass
class _Parser:
    text: str
    pos: int = 0

    def parse(self, resolve):
        self.resolve = resolve
        value = self._comparison()
        self._skip()
        if self.pos != len(self.text):
            raise ExcelError(f"не разобрано: {self.text[self.pos:]}")
        return value

    def _skip(self) -> None:
        while self.pos < len(self.text) and self.text[self.pos].isspace():
            self.pos += 1

    def _comparison(self):
        left = self._addition()
        self._skip()
        for op in (">=", "<=", "<>", "=", ">", "<"):
            if self.text.startswith(op, self.pos):
                self.pos += len(op)
                right = self._addition()
                return _compare(left, op, right)
        return left

    def _addition(self):
        value = self._product()
        while True:
            self._skip()
            if self.pos < len(self.text) and self.text[self.pos] in "+-":
                op = self.text[self.pos]
                self.pos += 1
                right = self._product()
                value = _num(value) + _num(right) if op == "+" else _num(value) - _num(right)
            else:
                return value

    def _product(self):
        value = self._unary()
        while True:
            self._skip()
            if self.pos < len(self.text) and self.text[self.pos] in "*/":
                op = self.text[self.pos]
                self.pos += 1
                right = self._unary()
                if op == "*":
                    value = _num(value) * _num(right)
                elif _num(right) == 0:
                    raise ExcelError("деление на ноль")
                else:
                    value = _num(value) / _num(right)
            else:
                return value

    def _unary(self):
        self._skip()
        if self.pos < len(self.text) and self.text[self.pos] == "-":
            self.pos += 1
            return -_num(self._unary())
        return self._primary()

    def _primary(self):
        self._skip()
        if self.pos >= len(self.text):
            raise ExcelError("формула обрывается")
        char = self.text[self.pos]
        if char == '"':
            return self._string()
        if char == "(":
            self.pos += 1
            value = self._comparison()
            self._skip()
            if self.pos >= len(self.text) or self.text[self.pos] != ")":
                raise ExcelError("нет закрывающей скобки")
            self.pos += 1
            return value
        if char.isalpha() or char in "$_":
            token = self._token()
            self._skip()
            if self.pos < len(self.text) and self.text[self.pos] == "(":
                return self._call(token)
            upper = token.upper()
            if upper == "TRUE":
                return True
            if upper == "FALSE":
                return False
            return self.resolve(_ref_name(token))
        return self._number()

    def _string(self) -> str:
        self.pos += 1
        chars: list[str] = []
        while self.pos < len(self.text):
            char = self.text[self.pos]
            self.pos += 1
            if char == '"':
                if self.pos < len(self.text) and self.text[self.pos] == '"':
                    chars.append('"')
                    self.pos += 1
                    continue
                return "".join(chars)
            chars.append(char)
        raise ExcelError("строка не закрыта")

    def _token(self) -> str:
        start = self.pos
        while self.pos < len(self.text) and (self.text[self.pos].isalnum() or self.text[self.pos] in "$_."):
            self.pos += 1
        return self.text[start:self.pos]

    def _number(self):
        start = self.pos
        while self.pos < len(self.text) and (self.text[self.pos].isdigit() or self.text[self.pos] == "."):
            self.pos += 1
        if start == self.pos:
            raise ExcelError(f"не понято: {self.text[self.pos:]}")
        raw = self.text[start:self.pos]
        return float(raw) if "." in raw else int(raw)

    def _call(self, name: str):
        self.pos += 1
        args: list[str] = []
        current: list[str] = []
        depth = 0
        while self.pos < len(self.text):
            char = self.text[self.pos]
            if char == '"':
                current.append(self._raw_string())
                continue
            if char == "(":
                depth += 1
            elif char == ")" and depth == 0:
                self.pos += 1
                args.append("".join(current).strip())
                return _call(name, [arg for arg in args if arg != ""], self)
            elif char == "," and depth == 0:
                args.append("".join(current).strip())
                current = []
                self.pos += 1
                continue
            elif char == ")":
                depth -= 1
            current.append(char)
            self.pos += 1
        raise ExcelError(f"вызов {name} не закрыт")

    def _raw_string(self) -> str:
        start = self.pos
        self.pos += 1
        while self.pos < len(self.text):
            if self.text[self.pos] == '"':
                self.pos += 1
                if self.pos < len(self.text) and self.text[self.pos] == '"':
                    self.pos += 1
                    continue
                return self.text[start:self.pos]
            self.pos += 1
        raise ExcelError("строка не закрыта")


def _num(value) -> float:
    if isinstance(value, bool) or not isinstance(value, (int, float)):
        raise ExcelError(f"нужно число, а не {value!r}")
    return value


def _compare(left, op: str, right) -> bool:
    if op == "=":
        return left == right
    if op == "<>":
        return left != right
    left_n, right_n = _num(left), _num(right)
    if op == ">":
        return left_n > right_n
    if op == "<":
        return left_n < right_n
    if op == ">=":
        return left_n >= right_n
    return left_n <= right_n


def _ref_name(token: str) -> str:
    return token.replace("$", "").upper()


def _is_number(value) -> bool:
    return isinstance(value, (int, float)) and not isinstance(value, bool)


def _call(name: str, args: list[str], parser: _Parser):
    upper = name.upper()

    def ev(arg: str):
        return _Parser(arg).parse(parser.resolve)

    if upper == "IF":
        if len(args) != 3:
            raise ExcelError("IF ждёт 3 аргумента")
        return ev(args[1]) if ev(args[0]) else ev(args[2])
    if upper == "IFERROR":
        if len(args) != 2:
            raise ExcelError("IFERROR ждёт 2 аргумента")
        try:
            return ev(args[0])
        except ExcelError:
            return ev(args[1])
    if upper == "OR":
        return any(bool(ev(arg)) for arg in args)
    if upper == "AND":
        return all(bool(ev(arg)) for arg in args)
    if upper == "NOT":
        if len(args) != 1:
            raise ExcelError("NOT ждёт 1 аргумент")
        return not bool(ev(args[0]))
    if upper == "ISNUMBER":
        if len(args) != 1:
            raise ExcelError("ISNUMBER ждёт 1 аргумент")
        try:
            return _is_number(ev(args[0]))
        except ExcelError:
            return False
    raise ExcelError(f"функция {name} не поддерживается")


def evaluate_formula(formula: str, resolve) -> object:
    text = formula[1:] if formula.startswith("=") else formula
    return _Parser(text).parse(resolve)


def evaluate_sheet(cells: dict[str, object]) -> dict[str, object]:
    """Считает формулы листа. cells: адрес -> число, строка или формула с '='."""
    values: dict[str, object] = {}
    visiting: set[str] = set()

    def resolve(addr: str):
        key = addr.upper()
        if key in values:
            return values[key]
        if key in visiting:
            raise ExcelError(f"цикл в {key}")
        if key not in cells:
            raise ExcelError(f"пустая ячейка {key}")
        raw = cells[key]
        if isinstance(raw, str) and raw.startswith("="):
            visiting.add(key)
            try:
                values[key] = evaluate_formula(raw, resolve)
            finally:
                visiting.discard(key)
            return values[key]
        values[key] = raw
        return raw

    for addr, raw in cells.items():
        if isinstance(raw, str) and raw.startswith("="):
            resolve(addr)
        else:
            values[addr.upper()] = raw
    return values


def plain_number(value: object) -> object:
    if isinstance(value, float):
        if abs(value - round(value)) < 1e-9:
            return int(round(value))
        return round(value, 2)
    return value


_ONES_M = ["", "одному", "двум", "трём", "четырём", "пяти", "шести", "семи", "восьми", "девяти"]
_ONES_F = ["", "одной", "двум", "трём", "четырём", "пяти", "шести", "семи", "восьми", "девяти"]
_TEENS = [
    "десяти",
    "одиннадцати",
    "двенадцати",
    "тринадцати",
    "четырнадцати",
    "пятнадцати",
    "шестнадцати",
    "семнадцати",
    "восемнадцати",
    "девятнадцати",
]
_TENS = ["", "", "двадцати", "тридцати", "сорока", "пятидесяти", "шестидесяти", "семидесяти", "восьмидесяти", "девяноста"]
_HUNDREDS = ["", "ста", "двумстам", "трёмстам", "четырёмстам", "пятистам", "шестистам", "семистам", "восьмистам", "девятистам"]


def _dative_group(number: int, feminine: bool) -> str:
    words: list[str] = []
    hundreds, rest = divmod(number, 100)
    if hundreds:
        words.append(_HUNDREDS[hundreds])
    if 10 <= rest <= 19:
        words.append(_TEENS[rest - 10])
        return " ".join(words)
    tens, ones = divmod(rest, 10)
    if tens:
        words.append(_TENS[tens])
    if ones:
        words.append((_ONES_F if feminine else _ONES_M)[ones])
    return " ".join(words)


def _scale(number: int, one: str, few: str, many: str) -> str:
    tail = number % 100
    if 10 <= tail <= 19:
        return many
    last = tail % 10
    if last == 1:
        return one
    if 2 <= last <= 4:
        return few
    return many


def rubles_in_words(amount: int) -> str:
    """Сумма в дательном падеже, как в скобках договора: 5000000 -> «пяти миллионам»."""
    if amount < 0:
        raise ValueError("сумма не может быть отрицательной")
    if amount == 0:
        return "нулю"
    parts: list[str] = []
    billions, rest = divmod(amount, 1_000_000_000)
    millions, rest = divmod(rest, 1_000_000)
    thousands, ones = divmod(rest, 1_000)
    if billions:
        parts.append(f"{_dative_group(billions, False)} {_scale(billions, 'миллиарду', 'миллиардам', 'миллиардам')}")
    if millions:
        parts.append(f"{_dative_group(millions, False)} {_scale(millions, 'миллиону', 'миллионам', 'миллионам')}")
    if thousands:
        parts.append(f"{_dative_group(thousands, True)} {_scale(thousands, 'тысяче', 'тысячам', 'тысячам')}")
    if ones:
        parts.append(_dative_group(ones, False))
    return " ".join(part for part in parts if part)


def money_phrase(amount: float) -> str:
    """Запись суммы как в договоре: 6000000 -> «6 000 000 (шести миллионам)»."""
    if isinstance(amount, float) and not amount.is_integer():
        raise ValueError("в договоре сумма пишется целым числом рублей")
    whole = int(amount)
    digits = f"{whole:,}".replace(",", " ")
    return f"{digits} ({rubles_in_words(whole)})"


def load_sheet_cells(worksheet) -> dict[str, object]:
    cells: dict[str, object] = {}
    for row in worksheet.iter_rows():
        for cell in row:
            if cell.value is None:
                continue
            cells[cell.coordinate.upper()] = cell.value
    return cells


def sheet_values(worksheet) -> dict[str, object]:
    raw = load_sheet_cells(worksheet)
    calculated = evaluate_sheet(raw)
    return {addr: plain_number(value) for addr, value in calculated.items()}


def formula_address(value: object) -> bool:
    return isinstance(value, str) and value.startswith("=")


def formula_constants(formula: str) -> list[str]:
    """Числа, записанные прямо в формуле, без адресов ячеек и без текста в кавычках."""
    return [raw for _, _, _, raw in _number_tokens(formula)]


def replace_formula_constant(formula: str, old: float, new: float) -> tuple[str, int]:
    """Меняет в формуле константу old на new. Ссылки вроде B30 не трогает."""
    tokens = [token for token in _number_tokens(formula) if abs(token[2] - float(old)) < 1e-9]
    if not tokens:
        return formula, 0
    updated = formula
    for start, end, _, raw in reversed(tokens):
        updated = updated[:start] + _render_constant(raw, new) + updated[end:]
    return updated, len(tokens)


def _number_tokens(formula: str) -> list[tuple[int, int, float, str]]:
    tokens: list[tuple[int, int, float, str]] = []
    index = 0
    while index < len(formula):
        char = formula[index]
        if char == '"':
            index += 1
            while index < len(formula):
                if formula[index] == '"':
                    index += 1
                    if index < len(formula) and formula[index] == '"':
                        index += 1
                        continue
                    break
                index += 1
            continue
        reference = re.match(r"\$?[A-Za-z]{1,3}\$?\d+", formula[index:])
        if reference and (index == 0 or not formula[index - 1].isalnum()):
            index += reference.end()
            continue
        number = re.match(r"\d+(?:\.\d+)?%?", formula[index:])
        if number and (index == 0 or not formula[index - 1].isalpha()):
            raw = number.group()
            body = raw[:-1] if raw.endswith("%") else raw
            tokens.append((index, index + len(raw), float(body), raw))
            index += number.end()
            continue
        index += 1
    return tokens


def _render_constant(raw: str, new: float) -> str:
    suffix = "%" if raw.endswith("%") else ""
    if suffix or "." in raw or not float(new).is_integer():
        body = format(float(new), "g")
    else:
        body = str(int(new))
    return body + suffix
