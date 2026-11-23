"""Small, safe Excel formula evaluator (no eval/exec).

Supports the subset used by the production workbooks: numbers, same-sheet cell
references and ranges, + - * /, parentheses, unary +/-, and SUM/MIN/MAX/AVERAGE.
Anything else raises Unsupported so the caller can keep Excel's cached value.
"""
import re
from functools import lru_cache

from openpyxl.utils import column_index_from_string, get_column_letter


class EvalError(Exception):
    """An Excel error value such as #DIV/0!."""

    def __init__(self, code):
        super().__init__(code)
        self.code = code


class Unsupported(Exception):
    """Formula uses syntax or functions this evaluator does not implement."""


_TOKEN = re.compile(
    r"\s*(?:(?P<num>\d+\.?\d*(?:[eE][+-]?\d+)?|\.\d+)"
    r"|(?P<range>\$?[A-Za-z]{1,3}\$?\d+:\$?[A-Za-z]{1,3}\$?\d+)"
    r"|(?P<func>[A-Za-z_][A-Za-z0-9_.]*)\("
    r"|(?P<ref>\$?[A-Za-z]{1,3}\$?\d+)"
    r"|(?P<op>[-+*/(),]))"
)
_FUNCS = {"SUM", "MIN", "MAX", "AVERAGE"}


def _tokenize(s):
    pos, out = 0, []
    while pos < len(s):
        if not s[pos:].strip():
            break
        m = _TOKEN.match(s, pos)
        if not m:
            raise Unsupported(f"unsupported syntax near {s[pos:pos + 12]!r}")
        pos = m.end()
        kind = m.lastgroup
        val = m.group(kind)
        if kind == "func":
            out.append(("func", val.upper()))
            out.append(("op", "("))
        else:
            out.append((kind, val))
    return out


class _Parser:
    def __init__(self, toks):
        self.t, self.i = toks, 0

    def peek(self):
        return self.t[self.i] if self.i < len(self.t) else (None, None)

    def take(self):
        tok = self.peek()
        self.i += 1
        return tok

    def expr(self):
        node = self.term()
        while self.peek() in (("op", "+"), ("op", "-")):
            op = self.take()[1]
            node = ("bin", op, node, self.term())
        return node

    def term(self):
        node = self.unary()
        while self.peek() in (("op", "*"), ("op", "/")):
            op = self.take()[1]
            node = ("bin", op, node, self.unary())
        return node

    def unary(self):
        if self.peek() in (("op", "-"), ("op", "+")):
            op = self.take()[1]
            return ("neg" if op == "-" else "pos", self.unary())
        return self.primary()

    def primary(self):
        kind, val = self.take()
        if kind == "num":
            return ("num", float(val))
        if kind == "ref":
            return ("ref", val.replace("$", "").upper())
        if kind == "range":
            a, b = val.replace("$", "").upper().split(":")
            return ("range", a, b)
        if kind == "func":
            if val not in _FUNCS:
                raise Unsupported(f"function {val} not supported")
            self.take()  # '('
            args = []
            if self.peek() != ("op", ")"):
                args.append(self.expr())
                while self.peek() == ("op", ","):
                    self.take()
                    args.append(self.expr())
            if self.take() != ("op", ")"):
                raise Unsupported("missing )")
            return ("call", val, args)
        if (kind, val) == ("op", "("):
            node = self.expr()
            if self.take() != ("op", ")"):
                raise Unsupported("missing )")
            return node
        raise Unsupported("unexpected token")


@lru_cache(maxsize=None)
def parse_formula(formula: str):
    s = formula[1:] if formula.startswith("=") else formula
    p = _Parser(_tokenize(s))
    node = p.expr()
    if p.peek()[0] is not None:
        raise Unsupported("trailing tokens")
    return node


def _split(coord):
    m = re.match(r"([A-Z]+)(\d+)$", coord)
    return column_index_from_string(m.group(1)), int(m.group(2))


class Sheet:
    """Evaluates formulas over {coord: (formula|None, value)} with memoisation.

    For a formula cell, `value` is Excel's cached result (a number, text, or an
    error string such as '#DIV/0!'). Constants are used as-is.
    """

    def __init__(self, cells):
        self.cells = cells
        self.memo = {}
        self._stack = set()

    def get(self, coord):
        coord = coord.upper()
        if coord in self.memo:
            tag, val = self.memo[coord]
            if tag == "err":
                raise EvalError(val)
            return val
        f, v = self.cells.get(coord, (None, None))
        if f is None:
            self.memo[coord] = ("ok", v)
            return v
        if coord in self._stack:
            raise EvalError("#REF!")
        self._stack.add(coord)
        try:
            res = self._eval(parse_formula(f))
            if res is None:
                res = 0.0  # a formula that returns an empty cell shows 0 in Excel
            self.memo[coord] = ("ok", res)
            return res
        except EvalError as e:
            self.memo[coord] = ("err", e.code)
            raise
        finally:
            self._stack.discard(coord)

    def _num(self, v):
        if v is None:
            return 0.0
        if isinstance(v, bool):
            return float(v)
        if isinstance(v, (int, float)):
            return float(v)
        if isinstance(v, str):
            try:
                return float(v)
            except ValueError:
                raise EvalError("#VALUE!")
        raise EvalError("#VALUE!")

    def _range_values(self, a, b):
        c1, r1 = _split(a)
        c2, r2 = _split(b)
        for r in range(min(r1, r2), max(r1, r2) + 1):
            for c in range(min(c1, c2), max(c1, c2) + 1):
                yield self.get(f"{get_column_letter(c)}{r}")

    def _collect(self, args):
        nums = []
        for a in args:
            if a[0] == "range":
                nums += [float(v) for v in self._range_values(a[1], a[2])
                         if isinstance(v, (int, float)) and not isinstance(v, bool)]
            elif a[0] == "ref":
                v = self.get(a[1])  # text/blank in a reference is ignored
                if isinstance(v, (int, float)) and not isinstance(v, bool):
                    nums.append(float(v))
            else:
                nums.append(self._num(self._eval(a)))
        return nums

    def _eval(self, n):
        t = n[0]
        if t == "num":
            return n[1]
        if t == "ref":
            return self.get(n[1])
        if t == "range":
            raise EvalError("#VALUE!")
        if t == "neg":
            return -self._num(self._eval(n[1]))
        if t == "pos":
            return self._num(self._eval(n[1]))
        if t == "bin":
            a, b = self._num(self._eval(n[2])), self._num(self._eval(n[3]))
            op = n[1]
            if op == "+":
                return a + b
            if op == "-":
                return a - b
            if op == "*":
                return a * b
            if b == 0:
                raise EvalError("#DIV/0!")
            return a / b
        if t == "call":
            nums = self._collect(n[2])
            if n[1] == "SUM":
                return sum(nums)
            if n[1] == "MIN":
                return min(nums) if nums else 0.0
            if n[1] == "MAX":
                return max(nums) if nums else 0.0
            if not nums:
                raise EvalError("#DIV/0!")
            return sum(nums) / len(nums)
        raise Unsupported(t)


def evaluate_all(cells):
    """Evaluate every formula cell. Returns {coord: ('ok', value) | ('err', code) | ('unsupported', msg)}."""
    sheet = Sheet(cells)
    out = {}
    for coord, (f, _v) in cells.items():
        if f is None:
            continue
        try:
            out[coord] = ("ok", sheet.get(coord))
        except EvalError as e:
            out[coord] = ("err", e.code)
        except Unsupported as e:
            out[coord] = ("unsupported", str(e))
    return out
