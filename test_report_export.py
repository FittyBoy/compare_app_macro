"""Checks for the report exporter (no UI / no .xlsm needed)."""

import os
import tempfile

from compare_engine import Job, compare_modules, FileResult
from report_export import build_report, export_report


def _fixture():
    jobs = [
        Job(2, "AR", "file_diff", "C:/c1.xlsm", "C:/d1.xlsm"),
        Job(3, "AR", "file_same", "C:/c2.xlsm", "C:/d2.xlsm"),
        Job(4, "OQC", "file_err", "C:/c3.xlsm", "C:/d3.xlsm"),
        Job(5, "OQC", "file_pending", "C:/c4.xlsm", "C:/d4.xlsm"),
    ]
    results = {
        0: compare_modules({"Module1": "a\nx=1", "OnlyC": "z"}, {"Module1": "a\nx=2"}),
        1: compare_modules({"M": "same"}, {"M": "same"}),
        2: FileResult(status="error", error="network path not reachable"),
        # index 3 intentionally absent -> pending
    }
    return jobs, results


def test_counts():
    jobs, results = _fixture()
    d = build_report(jobs, results, "src.xlsx", "tester")
    assert d.n_total == 4
    assert d.n_diff == 1
    assert d.n_error == 1
    assert d.n_same == 1
    assert d.n_pending == 1


def test_summary_labels_and_pending():
    jobs, results = _fixture()
    d = build_report(jobs, results, "src.xlsx", "tester")
    by_file = {r.file_name: r for r in d.summary}
    assert by_file["file_diff"].result_label == "DIFF"
    assert by_file["file_same"].result_label == "OK (match)"
    assert by_file["file_err"].result_label == "ERROR"
    assert by_file["file_pending"].result_label == "(not compared)"
    assert "OnlyC" in by_file["file_diff"].note


def test_details_only_for_diff_and_error():
    jobs, results = _fixture()
    d = build_report(jobs, results, "src.xlsx", "tester")
    files = {r.file_name for r in d.details}
    assert "file_diff" in files
    assert "file_err" in files
    assert "file_same" not in files       # matching files produce no detail rows
    assert any(r.module == "OnlyC" for r in d.details)


def test_writes_xlsx_file():
    jobs, results = _fixture()
    with tempfile.TemporaryDirectory() as td:
        p = os.path.join(td, "r.xlsx")
        export_report(p, jobs, results, "src.xlsx", "tester")
        assert os.path.exists(p) and os.path.getsize(p) > 0


def test_writes_html_file():
    jobs, results = _fixture()
    with tempfile.TemporaryDirectory() as td:
        p = os.path.join(td, "r.html")
        export_report(p, jobs, results, "src.xlsx", "tester")
        text = open(p, encoding="utf-8").read()
        assert "AGC Microglass" in text
        assert "file_diff" in text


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
