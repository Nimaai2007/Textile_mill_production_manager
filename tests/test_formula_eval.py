import math

import pytest

from app.formula_eval import EvalError, Sheet, evaluate_all
from app.parser import load_eval_cells

from .conftest import FIXTURE


def test_parity_with_excels_cached_values_for_all_1640_formulas():
    cells = load_eval_cells(FIXTURE)
    res = evaluate_all(cells)
    assert len(res) == 1640
    bad = []
    for coord, (tag, val) in res.items():
        cached = cells[coord][1]
        if isinstance(cached, str) and cached.startswith("#"):
            ok = tag == "err" and val == cached
        else:
            ok = tag == "ok" and math.isclose(float(val), float(cached or 0), rel_tol=1e-9, abs_tol=1e-9)
        if not ok:
            bad.append((coord, cells[coord][0], cached, (tag, val)))
    assert not bad, bad[:5]


def s(cells):
    return Sheet({k: (v if isinstance(v, tuple) else (None, v)) for k, v in cells.items()})


def test_basic_arithmetic_and_precedence():
    sh = s({"A1": 2, "B1": 3, "C1": ("=A1+B1*4", None), "D1": ("=(A1+B1)*4", None), "E1": ("=-A1+10", None)})
    assert sh.get("C1") == 14 and sh.get("D1") == 20 and sh.get("E1") == 8


def test_sum_ignores_text_and_blanks_even_in_label_column():
    sh = s({"B1": "PRODN", "C1": 5, "D1": ("=SUM(B1:C2)", None)})
    assert sh.get("D1") == 5


def test_division_by_zero_and_empty_cells():
    sh = s({"A1": 4, "B1": ("=A1/C1", None), "D1": ("=A1/0", None)})
    for c in ("B1", "D1"):
        with pytest.raises(EvalError) as e:
            sh.get(c)
        assert e.value.code == "#DIV/0!"


def test_errors_propagate_through_dependents():
    sh = s({"A1": 1, "B1": ("=A1/0", None), "C1": ("=B1+1", None), "D1": ("=SUM(B1:C1)", None)})
    for c in ("C1", "D1"):
        with pytest.raises(EvalError):
            sh.get(c)


def test_unsupported_functions_are_reported_not_guessed():
    res = evaluate_all({"A1": (None, 1), "B1": ("=VLOOKUP(A1,A1:A2,1)", None), "C1": ("=A1^2", None)})
    assert res["B1"][0] == "unsupported" and res["C1"][0] == "unsupported"


def test_no_python_eval_possible():
    res = evaluate_all({"A1": ("=__import__('os').system('echo hi')", None)})
    assert res["A1"][0] == "unsupported"


def test_circular_reference_is_an_error_not_a_crash():
    res = evaluate_all({"A1": ("=B1+1", None), "B1": ("=A1+1", None)})
    assert res["A1"][0] == "err"
