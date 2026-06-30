"""Engine layer for the Macro VBA compare tool.

Responsibilities (no UI here, so it stays unit-testable):
  * read the Excel job list (Process / File Name / path C / path D)
  * extract VBA source per module from an .xlsm file via olevba
  * diff the two files module-by-module and produce:
       - aligned rows for a side-by-side view
       - a human readable log of where things differ
"""

from __future__ import annotations

import difflib
from dataclasses import dataclass, field
from typing import Dict, List, Optional, Tuple


# --------------------------------------------------------------------------- #
#  Excel job list
# --------------------------------------------------------------------------- #
@dataclass
class Job:
    row: int            # source row in the sheet (for reference)
    process: str        # column A
    file_name: str      # column B
    path_c: str         # column C  -> Master Macro [QC]  (the reference / master)
    path_d: str         # column D  -> Macro [PD]         (the one being checked)


def load_jobs(xlsx_path: str, sheet_name: str = "Link Macro check") -> List[Job]:
    """Read every data row that has both a C and D path."""
    import openpyxl

    wb = openpyxl.load_workbook(xlsx_path, data_only=True, read_only=True)
    ws = wb[sheet_name] if sheet_name in wb.sheetnames else wb.worksheets[0]

    jobs: List[Job] = []
    for r in range(2, ws.max_row + 1):
        process = ws.cell(row=r, column=1).value
        file_name = ws.cell(row=r, column=2).value
        path_c = ws.cell(row=r, column=3).value
        path_d = ws.cell(row=r, column=4).value
        if not path_c and not path_d:
            continue
        jobs.append(
            Job(
                row=r,
                process=_s(process),
                file_name=_s(file_name),
                path_c=_s(path_c),
                path_d=_s(path_d),
            )
        )
    wb.close()
    return jobs


def _s(v) -> str:
    return "" if v is None else str(v).strip()


# --------------------------------------------------------------------------- #
#  VBA extraction
# --------------------------------------------------------------------------- #
def extract_vba_modules(path: str) -> Dict[str, str]:
    """Return {module_name: source_code} for one .xlsm/.xls file.

    Raises on unreadable / missing file so the caller can flag the row.
    Returns an empty dict if the file simply has no macros.
    """
    from oletools.olevba import VBA_Parser

    parser = VBA_Parser(path)
    try:
        modules: Dict[str, str] = {}
        if not parser.detect_vba_macros():
            return modules
        for (_subname, _stream, vba_filename, vba_code) in parser.extract_macros():
            name = (vba_filename or "Module").strip()
            if name in modules:        # extremely rare name clash -> keep both
                name = f"{name}#{len(modules)}"
            modules[name] = vba_code or ""
        return modules
    finally:
        parser.close()


# --------------------------------------------------------------------------- #
#  Diff
# --------------------------------------------------------------------------- #
# A side-by-side row: tag is one of equal / replace / delete / insert.
# delete = present in C only, insert = present in D only.
Row = Tuple[str, Optional[int], str, Optional[int], str]


@dataclass
class ModuleResult:
    name: str
    status: str                      # "same" | "diff" | "only_c" | "only_d"
    rows: List[Row] = field(default_factory=list)
    log: List[str] = field(default_factory=list)


@dataclass
class FileResult:
    status: str                      # "same" | "diff" | "error"
    modules: List[ModuleResult] = field(default_factory=list)
    diff_module_count: int = 0
    error: str = ""

    @property
    def log_text(self) -> str:
        if self.status == "error":
            return f"Cannot read file: {self.error}"
        out: List[str] = []
        for m in self.modules:
            if m.status == "same":
                continue
            header = {
                "diff": f"# {m.name} - DIFFERENT",
                "only_c": f"# {m.name} - only in C[QC], missing in D[PD]",
                "only_d": f"# {m.name} - only in D[PD], missing in C[QC]",
            }[m.status]
            out.append(header)
            out.extend(f"    {line}" for line in m.log)
            out.append("")
        if not out:
            return "No differences - all modules match."
        return "\n".join(out).rstrip()


def _normalize(code: str) -> List[str]:
    """Split into lines, ignoring trailing whitespace and line-ending style."""
    return [ln.rstrip() for ln in code.splitlines()]


def compare_modules(c_modules: Dict[str, str], d_modules: Dict[str, str]) -> FileResult:
    names = sorted(set(c_modules) | set(d_modules), key=str.lower)
    result = FileResult(status="same")

    for name in names:
        in_c = name in c_modules
        in_d = name in d_modules

        if in_c and not in_d:
            c_lines = _normalize(c_modules[name])
            rows = [("delete", i + 1, t, None, "") for i, t in enumerate(c_lines)]
            result.modules.append(
                ModuleResult(name, "only_c", rows, [f"module exists only in C[QC] ({len(c_lines)} lines)"])
            )
            result.diff_module_count += 1
            continue

        if in_d and not in_c:
            d_lines = _normalize(d_modules[name])
            rows = [("insert", None, "", i + 1, t) for i, t in enumerate(d_lines)]
            result.modules.append(
                ModuleResult(name, "only_d", rows, [f"module exists only in D[PD] ({len(d_lines)} lines)"])
            )
            result.diff_module_count += 1
            continue

        c_lines = _normalize(c_modules[name])
        d_lines = _normalize(d_modules[name])
        rows, log = _diff_lines(c_lines, d_lines)
        status = "same" if not log else "diff"
        result.modules.append(ModuleResult(name, status, rows, log))
        if status == "diff":
            result.diff_module_count += 1

    result.status = "diff" if result.diff_module_count else "same"
    return result


def _diff_lines(c_lines: List[str], d_lines: List[str]) -> Tuple[List[Row], List[str]]:
    sm = difflib.SequenceMatcher(a=c_lines, b=d_lines, autojunk=False)
    rows: List[Row] = []
    log: List[str] = []

    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        if tag == "equal":
            for k in range(i2 - i1):
                rows.append(("equal", i1 + k + 1, c_lines[i1 + k], j1 + k + 1, d_lines[j1 + k]))
        elif tag == "replace":
            span = max(i2 - i1, j2 - j1)
            for k in range(span):
                ci = i1 + k
                dj = j1 + k
                c_no = ci + 1 if ci < i2 else None
                d_no = dj + 1 if dj < j2 else None
                rows.append((
                    "replace",
                    c_no, c_lines[ci] if c_no else "",
                    d_no, d_lines[dj] if d_no else "",
                ))
            log.append(_range_text(i1, i2, "C[QC]") + " <-> " + _range_text(j1, j2, "D[PD]") + " : content differs")
        elif tag == "delete":
            for k in range(i1, i2):
                rows.append(("delete", k + 1, c_lines[k], None, ""))
            log.append(_range_text(i1, i2, "C[QC]") + " : in C[QC] but missing in D[PD]")
        elif tag == "insert":
            for k in range(j1, j2):
                rows.append(("insert", None, "", k + 1, d_lines[k]))
            log.append(_range_text(j1, j2, "D[PD]") + " : added in D[PD] (not in C[QC])")

    return rows, log


def _range_text(start: int, end: int, who: str) -> str:
    # start/end are 0-based python slice bounds -> human 1-based inclusive
    if end - start <= 1:
        return f"{who} line {start + 1}"
    return f"{who} line {start + 1}-{end}"


def compare_files(path_c: str, path_d: str) -> FileResult:
    """Top-level convenience: extract both sides and diff. Flags errors."""
    try:
        c_modules = extract_vba_modules(path_c)
    except Exception as e:                      # noqa: BLE001 - report to UI
        return FileResult(status="error", error=f"C[QC]: {e}")
    try:
        d_modules = extract_vba_modules(path_d)
    except Exception as e:                      # noqa: BLE001
        return FileResult(status="error", error=f"D[PD]: {e}")
    return compare_modules(c_modules, d_modules)
