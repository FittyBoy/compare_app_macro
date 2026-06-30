"""Quick checks for the diff engine (no Excel / no .xlsm needed)."""

from compare_engine import compare_modules


def test_identical_modules_report_same():
    c = {"Module1": "Sub A()\nx = 1\nEnd Sub"}
    d = {"Module1": "Sub A()\nx = 1\nEnd Sub"}
    res = compare_modules(c, d)
    assert res.status == "same"
    assert res.diff_module_count == 0


def test_trailing_whitespace_ignored():
    c = {"Module1": "x = 1\n"}
    d = {"Module1": "x = 1   "}
    assert compare_modules(c, d).status == "same"


def test_changed_line_is_flagged():
    c = {"Module1": "Sub A()\nx = 1\nEnd Sub"}
    d = {"Module1": "Sub A()\nx = 2\nEnd Sub"}
    res = compare_modules(c, d)
    assert res.status == "diff"
    assert res.diff_module_count == 1
    m = res.modules[0]
    assert any(r[0] == "replace" for r in m.rows)
    assert "differs" in " ".join(m.log)


def test_line_only_in_c():
    c = {"M": "a\nb\nc"}
    d = {"M": "a\nc"}
    res = compare_modules(c, d)
    assert res.status == "diff"
    assert any(r[0] == "delete" for r in res.modules[0].rows)


def test_line_only_in_d():
    c = {"M": "a\nc"}
    d = {"M": "a\nb\nc"}
    res = compare_modules(c, d)
    assert any(r[0] == "insert" for r in res.modules[0].rows)


def test_module_only_in_one_side():
    c = {"Module1": "x", "OnlyC": "y"}
    d = {"Module1": "x"}
    res = compare_modules(c, d)
    assert res.status == "diff"
    statuses = {m.name: m.status for m in res.modules}
    assert statuses["OnlyC"] == "only_c"
    assert statuses["Module1"] == "same"


def test_rows_stay_aligned_for_side_by_side():
    # both Text widgets must get the same number of visual rows
    c = {"M": "a\nb\nc\nd"}
    d = {"M": "a\nX\nY\nd"}
    rows = compare_modules(c, d).modules[0].rows
    # every row carries a (c_text, d_text) pair -> equal length by construction
    assert all(len(r) == 5 for r in rows)


if __name__ == "__main__":
    import sys
    funcs = [v for k, v in sorted(globals().items()) if k.startswith("test_")]
    failed = 0
    for fn in funcs:
        try:
            fn()
            print(f"PASS  {fn.__name__}")
        except AssertionError as e:
            failed += 1
            print(f"FAIL  {fn.__name__}: {e}")
    print(f"\n{len(funcs) - failed}/{len(funcs)} passed")
    sys.exit(1 if failed else 0)
