"""End-to-end integration tests verifying compile/remediate outputs pass QA and CLI contracts."""

from __future__ import annotations

import json
import subprocess
import sys
from pathlib import Path

from docx import Document
from docx.shared import Pt, RGBColor

from memo_docx.cli import main as cli_main
from memo_docx.presets import load_contract
from memo_docx.qa import validate_docx


def _write_sample_compile_project(base: Path) -> tuple[Path, Path]:
    (base / "data").mkdir(parents=True, exist_ok=True)
    (base / "data" / "metrics.csv").write_text(
        "variant,pass_rate,latency_ms\nbaseline,0.625,184.2\ntreated,0.950,141.7\n",
        encoding="utf-8",
    )
    bib = base / "refs.bib"
    bib.write_text(
        "@article{smith2024,\n"
        "  author = {Alice Smith and Bob Jones},\n"
        "  title = {Structured Document Compilation for Research Memos},\n"
        "  journal = {Journal of Reproducible Engineering},\n"
        "  year = {2024},\n"
        "  volume = {12},\n"
        "  number = {3},\n"
        "  pages = {41--58}\n"
        "}\n",
        encoding="utf-8",
    )
    md = base / "memo.md"
    md.write_text(
        "---\n"
        "title: \"End-to-End Integration Research Memo\"\n"
        "subtitle: \"Verifying Compile, CSL, Fields, and Schematron QA\"\n"
        "---\n\n"
        "::: {.abstract}\n"
        "**Abstract**: Treated accuracy reaches {{csv:data/metrics.csv:variant=treated:pass_rate:pct1}} "
        "versus {{csv:data/metrics.csv:variant=baseline:pass_rate:pct1}} at baseline [@smith2024].\n"
        ":::\n\n"
        "# 1. Formulation\n\n"
        "We evaluate the normalized objective shown in @eq:obj and summarize metrics in @tbl:summary.\n\n"
        "$$ J(\\theta) = \\frac{1}{N} \\sum_{i=1}^{N} (y_i - f_{\\theta}(x_i))^2 $$ {#eq:obj}\n\n"
        "```csv-table\n"
        "source: data/metrics.csv\n"
        "caption: \"Table 1: Synthetic Benchmark Results\"\n"
        "label: summary\n"
        "note: Values loaded dynamically from data/metrics.csv.\n"
        "columns: [variant, pass_rate, latency_ms]\n"
        "headers: [Variant, Pass Rate, Latency (ms)]\n"
        "formats:\n"
        "  pass_rate: pct1\n"
        "  latency_ms: num1\n"
        "```\n\n"
        "## 1.1 Discussion\n\n"
        "Budget cost remains under $100 per run while inline math $\\alpha + \\beta = 1$ compiles natively.\n\n"
        "# References\n",
        encoding="utf-8",
    )
    return md, bib


def _write_ugly_docx(path: Path) -> None:
    doc = Document()
    h = doc.add_paragraph()
    rh = h.add_run("1. Ugly Draft Overview")
    rh.bold = True
    rh.font.name = "Arial"
    rh.font.size = Pt(15)
    rh.font.color.rgb = RGBColor(0x1D, 0x4E, 0xD8)

    p = doc.add_paragraph()
    rp = p.add_run("Total spend is $250 while the rate follows $\\sigma_t = \\sqrt{252} \\cdot s_t$.")
    rp.font.name = "Calibri"
    rp.font.size = Pt(11)
    rp.font.color.rgb = RGBColor(0x33, 0x41, 0x55)

    tbl = doc.add_table(rows=3, cols=3)
    headers = ["Model", "Score", "Delta"]
    rows = [["Base", "0.71", "+0.00"], ["V2", "0.94", "+0.23"]]
    for j, text in enumerate(headers):
        tbl.rows[0].cells[j].text = text
    for i, rvals in enumerate(rows, start=1):
        for j, text in enumerate(rvals):
            tbl.rows[i].cells[j].text = text
    doc.save(str(path))


def test_cli_doctor_reports_ready(capsys) -> None:
    code = cli_main(["doctor", "--json"])
    assert code == 0
    payload = json.loads(capsys.readouterr().out)
    assert payload["ready_for_compile"] is True
    assert payload["lua_filter_present"] is True
    assert len(payload["csl_styles"]) == 3


def test_cli_compile_passes_strict_qa(tmp_path: Path, capsys) -> None:
    md, bib = _write_sample_compile_project(tmp_path)
    out_docx = tmp_path / "compiled.docx"

    code = cli_main(
        [
            "compile",
            str(md),
            "-o",
            str(out_docx),
            "--preset",
            "monograph",
            "--bibliography",
            str(bib),
            "--csl",
            "en-numeric",
            "--toc",
            "--json",
        ]
    )
    out_text = capsys.readouterr().out
    assert code == 0, out_text
    payload = json.loads(out_text)
    assert payload["qa"]["passed"] is True
    assert payload["qa"]["stats"]["errors"] == 0

    strict_report = validate_docx(out_docx, load_contract("monograph"), strict=True)
    assert strict_report.passed is True, strict_report.to_json()


def test_cli_remediate_and_redline_pass_qa(tmp_path: Path, capsys) -> None:
    ugly = tmp_path / "ugly.docx"
    _write_ugly_docx(ugly)

    clean = tmp_path / "clean.docx"
    code_clean = cli_main(["remediate", str(ugly), "-o", str(clean), "--preset", "monograph", "--json"])
    out_clean = capsys.readouterr().out
    assert code_clean == 0, out_clean
    assert json.loads(out_clean)["qa"]["passed"] is True

    redlined = tmp_path / "redlined.docx"
    code_red = cli_main(
        [
            "remediate",
            str(ugly),
            "-o",
            str(redlined),
            "--preset",
            "monograph",
            "--redline",
            "--author",
            "ReviewerBot",
            "--json",
        ]
    )
    out_red = capsys.readouterr().out
    assert code_red == 0, out_red
    payload_red = json.loads(out_red)
    assert payload_red["redline"] is True
    assert payload_red["revisions_added"] > 0
    assert payload_red["qa"]["passed"] is True


def test_thin_skill_script_entrypoint_executes() -> None:
    script = Path(__file__).resolve().parent.parent / "scripts" / "memo_docx_cli.py"
    proc = subprocess.run(
        [sys.executable, str(script), "doctor", "--json"],
        capture_output=True,
        text=True,
        check=False,
    )
    assert proc.returncode == 0, proc.stderr
    assert json.loads(proc.stdout)["ready_for_compile"] is True
