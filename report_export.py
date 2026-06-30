"""Export comparison results to an Excel or HTML report.

Pure / UI-free so it can be unit tested. `export_report` dispatches by the
file extension chosen in the save dialog.

Inputs:
  jobs     : list[Job]                (from compare_engine.load_jobs)
  results  : dict[int, FileResult]    (job index -> result; missing = not compared)
"""

from __future__ import annotations

import html
from dataclasses import dataclass
from datetime import datetime
from typing import Dict, List

# status -> human label shown in the report
RESULT_LABEL = {
    "same": "OK (match)",
    "diff": "DIFF",
    "error": "ERROR",
    "pending": "(not compared)",
}
# status -> Excel fill / HTML colour
RESULT_COLOR = {
    "same": "E4F4E8",
    "diff": "FCE2DF",
    "error": "FBEFD3",
    "pending": "F0F1F3",
}


@dataclass
class SummaryRow:
    no: int
    process: str
    file_name: str
    status: str
    result_label: str
    diff_modules: str        # "" for error/pending
    note: str
    path_c: str
    path_d: str


@dataclass
class DetailRow:
    process: str
    file_name: str
    module: str
    module_status: str
    detail: str


@dataclass
class ReportData:
    generated: str
    user: str
    source: str
    n_total: int
    n_same: int
    n_diff: int
    n_error: int
    n_pending: int
    summary: List[SummaryRow]
    details: List[DetailRow]


# --------------------------------------------------------------------------- #
#  build the report data (pure)
# --------------------------------------------------------------------------- #
def build_report(jobs, results: Dict[int, object], source: str, user: str) -> ReportData:
    summary: List[SummaryRow] = []
    details: List[DetailRow] = []
    counts = {"same": 0, "diff": 0, "error": 0, "pending": 0}

    for idx, job in enumerate(jobs):
        res = results.get(idx)
        status = res.status if res is not None else "pending"
        counts[status] = counts.get(status, 0) + 1

        if status == "diff":
            ndiff = str(res.diff_module_count)
            names = [m.name for m in res.modules if m.status != "same"]
            note = "differs: " + ", ".join(names)
        elif status == "error":
            ndiff, note = "", res.error
        elif status == "same":
            ndiff, note = "0", ""
        else:
            ndiff, note = "", ""

        summary.append(SummaryRow(
            no=idx + 1, process=job.process, file_name=job.file_name,
            status=status, result_label=RESULT_LABEL[status],
            diff_modules=ndiff, note=note, path_c=job.path_c, path_d=job.path_d,
        ))

        if status == "error":
            details.append(DetailRow(job.process, job.file_name, "-", "error", res.error))
        elif status == "diff":
            for m in res.modules:
                if m.status == "same":
                    continue
                if m.log:
                    for line in m.log:
                        details.append(DetailRow(job.process, job.file_name, m.name, m.status, line))
                else:
                    details.append(DetailRow(job.process, job.file_name, m.name, m.status, ""))

    return ReportData(
        generated=datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        user=user, source=source,
        n_total=len(jobs), n_same=counts["same"], n_diff=counts["diff"],
        n_error=counts["error"], n_pending=counts["pending"],
        summary=summary, details=details,
    )


def export_report(path: str, jobs, results: Dict[int, object], source: str, user: str) -> ReportData:
    """Write the report; format chosen from the file extension."""
    data = build_report(jobs, results, source, user)
    if path.lower().endswith(".html") or path.lower().endswith(".htm"):
        _write_html(path, data)
    else:
        _write_excel(path, data)
    return data


# --------------------------------------------------------------------------- #
#  Excel writer
# --------------------------------------------------------------------------- #
def _write_excel(path: str, d: ReportData) -> None:
    import openpyxl
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

    wb = openpyxl.Workbook()
    blue = "0072CE"
    head_fill = PatternFill("solid", fgColor=blue)
    head_font = Font(bold=True, color="FFFFFF")
    title_font = Font(bold=True, size=14, color=blue)
    thin = Side(style="thin", color="D8DBE0")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    wrap = Alignment(vertical="top", wrap_text=True)

    # ---- Summary sheet ----
    ws = wb.active
    ws.title = "Summary"
    ws["A1"] = "AGC Microglass - Macro VBA Compare Report"
    ws["A1"].font = title_font
    ws["A2"] = f"Generated: {d.generated}    By: {d.user}    Source: {d.source}"
    ws["A3"] = (f"Total {d.n_total}   |   DIFF {d.n_diff}   |   ERROR {d.n_error}"
                f"   |   OK {d.n_same}   |   not compared {d.n_pending}")
    ws["A3"].font = Font(bold=True)

    headers = ["No", "Process", "File Name", "Result", "#Modules Diff", "Note",
               "C[QC] Path", "D[PD] Path"]
    hrow = 5
    for col, text in enumerate(headers, start=1):
        c = ws.cell(row=hrow, column=col, value=text)
        c.fill, c.font, c.border = head_fill, head_font, border
    widths = [5, 16, 34, 14, 14, 50, 60, 60]
    for col, w in enumerate(widths, start=1):
        ws.column_dimensions[ws.cell(row=hrow, column=col).column_letter].width = w

    for i, r in enumerate(d.summary):
        row = hrow + 1 + i
        fill = PatternFill("solid", fgColor=RESULT_COLOR[r.status])
        values = [r.no, r.process, r.file_name, r.result_label, r.diff_modules,
                  r.note, r.path_c, r.path_d]
        for col, v in enumerate(values, start=1):
            c = ws.cell(row=row, column=col, value=v)
            c.border, c.alignment = border, wrap
            if col == 4:           # colour the Result cell
                c.fill = fill
                c.font = Font(bold=True)
    ws.freeze_panes = f"A{hrow + 1}"
    ws.auto_filter.ref = f"A{hrow}:H{hrow + len(d.summary)}"

    # ---- Differences sheet ----
    wd = wb.create_sheet("Differences")
    dheaders = ["Process", "File Name", "Module", "Module Status", "Detail"]
    for col, text in enumerate(dheaders, start=1):
        c = wd.cell(row=1, column=col, value=text)
        c.fill, c.font, c.border = head_fill, head_font, border
    for col, w in enumerate([16, 34, 24, 14, 70], start=1):
        wd.column_dimensions[wd.cell(row=1, column=col).column_letter].width = w
    for i, r in enumerate(d.details):
        row = 2 + i
        for col, v in enumerate([r.process, r.file_name, r.module, r.module_status, r.detail], start=1):
            c = wd.cell(row=row, column=col, value=v)
            c.border, c.alignment = border, wrap
    wd.freeze_panes = "A2"
    if d.details:
        wd.auto_filter.ref = f"A1:E{1 + len(d.details)}"
    else:
        wd.cell(row=2, column=1, value="No differences found.")

    wb.save(path)


# --------------------------------------------------------------------------- #
#  HTML writer
# --------------------------------------------------------------------------- #
def _write_html(path: str, d: ReportData) -> None:
    with open(path, "w", encoding="utf-8") as f:
        f.write(render_html(d))


def render_html(d: ReportData) -> str:
    """Return the full HTML report as a string (reused for the email body)."""
    def esc(x) -> str:
        return html.escape(str(x))

    rows = []
    for r in d.summary:
        rows.append(
            f"<tr style='background:#{RESULT_COLOR[r.status]}'>"
            f"<td>{r.no}</td><td>{esc(r.process)}</td><td>{esc(r.file_name)}</td>"
            f"<td><b>{esc(r.result_label)}</b></td><td style='text-align:center'>{esc(r.diff_modules)}</td>"
            f"<td>{esc(r.note)}</td></tr>"
        )
    drows = []
    for r in d.details:
        drows.append(
            f"<tr><td>{esc(r.process)}</td><td>{esc(r.file_name)}</td>"
            f"<td>{esc(r.module)}</td><td>{esc(r.module_status)}</td>"
            f"<td><code>{esc(r.detail)}</code></td></tr>"
        )
    if not drows:
        drows.append("<tr><td colspan='5'>No differences found.</td></tr>")

    doc = f"""<!doctype html>
<html><head><meta charset="utf-8"><title>AGC Microglass - Macro VBA Compare Report</title>
<style>
 body {{ font-family: 'Segoe UI', Arial, sans-serif; color:#1F2329; margin:0; }}
 header {{ background:#0072CE; color:#fff; padding:16px 24px; }}
 header b {{ font-size:20px; }}
 .meta {{ padding:12px 24px; color:#444; }}
 .totals {{ font-weight:bold; }}
 h2 {{ padding:8px 24px; margin:16px 0 4px; }}
 table {{ border-collapse:collapse; width:calc(100% - 48px); margin:0 24px 24px; font-size:13px; }}
 th {{ background:#0072CE; color:#fff; text-align:left; padding:6px 8px; }}
 td {{ border:1px solid #D8DBE0; padding:5px 8px; vertical-align:top; }}
 code {{ background:#F4F6F8; padding:1px 4px; border-radius:3px; }}
</style></head><body>
<header><b>AGC Microglass</b> &nbsp;|&nbsp; Macro VBA Compare Report</header>
<div class="meta">
 Generated: {esc(d.generated)} &nbsp;&middot;&nbsp; By: {esc(d.user)} &nbsp;&middot;&nbsp; Source: {esc(d.source)}<br>
 <span class="totals">Total {d.n_total} | DIFF {d.n_diff} | ERROR {d.n_error} | OK {d.n_same} | not compared {d.n_pending}</span>
</div>
<h2>Summary</h2>
<table><tr><th>No</th><th>Process</th><th>File Name</th><th>Result</th><th>#Diff</th><th>Note</th></tr>
{''.join(rows)}
</table>
<h2>Differences</h2>
<table><tr><th>Process</th><th>File Name</th><th>Module</th><th>Status</th><th>Detail</th></tr>
{''.join(drows)}
</table>
</body></html>"""
    return doc
