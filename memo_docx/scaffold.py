from __future__ import annotations

import hashlib
import json
import shutil
from pathlib import Path
from typing import Any, Sequence

from PIL import Image, ImageDraw

from memo_docx.models import QaReport, QaSeverity
from memo_docx.presets import ASSETS_DIR, REPO_ROOT

SKILL_TARGETS: dict[str, tuple[str, str]] = {
    "agents": (".agents/skills/memo-docx", ".agents/skills/memo-docx"),
    "claude": (".claude/skills/memo-docx", ".claude/skills/memo-docx"),
    "codex": (".codex/skills/memo-docx", ".codex/skills/memo-docx"),
    "cursor": (".cursor/skills/memo-docx", ".cursor/skills/memo-docx"),
    "gemini": (".gemini/skills/memo-docx", ".gemini/skills/memo-docx"),
    "copilot": (".github/skills/memo-docx", ".copilot/skills/memo-docx"),
    "windsurf": (".windsurf/skills/memo-docx", ".windsurf/skills/memo-docx"),
    "cline": (".cline/skills/memo-docx", ".cline/skills/memo-docx"),
    "roo": (".roo/skills/memo-docx", ".roo/skills/memo-docx"),
    "opencode": (".opencode/skills/memo-docx", ".opencode/skills/memo-docx"),
    "hermes": (".hermes/skills/memo-docx", ".hermes/skills/memo-docx"),
}

RULE_RECOVERY_HINTS: dict[str, str] = {
    "MONOCHROME_ALL_BLACK": (
        "Pass --no-monochrome on remediate to keep document colors, or run "
        "'memo-docx extract-template exemplar.docx -o tpl' to derive a color-preserving contract."
    ),
    "MONOCHROME_ZERO_SHD": (
        "Pass --no-monochrome on remediate to keep background fills and highlights, or extract a non-monochrome contract."
    ),
    "BOOKTABS_RULES": (
        "Pass --no-tables on remediate to preserve custom table borders, or normalize tables to Booktabs."
    ),
    "BOOKTABS_WIDTH_EXACT": (
        "Pass --no-tables on remediate to keep custom table widths, or match the contract margins to the document."
    ),
    "STYLE_REAL_HEADINGS": (
        "Use real Heading 1-3 styles in Markdown/Word, or pass --no-headings on remediate to preserve manual heading sizes."
    ),
    "STYLE_DIRECT_FMT_RATIO": (
        "Move repeated inline font/size overrides into named paragraph styles, or run 'memo-docx remediate' to clean them."
    ),
    "TEXT_ZERO_STRAY_MARKDOWN": (
        "Check for unmatched $/$$/** tokens or unsupported LaTeX macros (or pass --no-latex on remediate)."
    ),
    "FIELDS_NO_ERROR_STRINGS": (
        "Verify every @eq:id, @tbl:id, and @fig:id cross-reference matches a defined {#eq:id}, label:, or {#fig:id} anchor."
    ),
    "OMML_ZERO_EMPTY_NODES": (
        "Fill empty LaTeX sub/superscript or fraction slots such as x_{} or \\frac{}{2}."
    ),
    "OMML_ZERO_RAW_BACKSLASH": (
        "Replace unsupported custom LaTeX macros with standard Pandoc texmath commands."
    ),
}


def qa_recovery_hints(report: QaReport) -> list[str]:
    seen: set[str] = set()
    hints: list[str] = []
    for finding in report.findings:
        if finding.severity != QaSeverity.ERROR:
            continue
        hint = RULE_RECOVERY_HINTS.get(finding.rule_id)
        if hint and hint not in seen:
            seen.add(hint)
            hints.append(f"[{finding.rule_id}] {hint}")
    return hints


def _draw_starter_chart(path: Path) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    w, h = 1100, 460
    img = Image.new("RGB", (w, h), (255, 255, 255))
    draw = ImageDraw.Draw(img)

    left, top, right, bot = 90, 45, w - 45, h - 65
    draw.rectangle([left, top, right, bot], outline=(30, 41, 59), width=2)
    for step in range(1, 4):
        gy = top + int((bot - top) * step / 4)
        draw.line([(left, gy), (right, gy)], fill=(226, 232, 240), width=1)

    baseline_pts = [
        (left + int((right - left) * i / 8), bot - int((bot - top) * v))
        for i, v in enumerate((0.18, 0.24, 0.21, 0.30, 0.27, 0.35, 0.33, 0.39, 0.42))
    ]
    treated_pts = [
        (left + int((right - left) * i / 8), bot - int((bot - top) * v))
        for i, v in enumerate((0.18, 0.31, 0.44, 0.53, 0.61, 0.68, 0.76, 0.83, 0.89))
    ]
    draw.line(baseline_pts, fill=(100, 116, 139), width=3)
    draw.line(treated_pts, fill=(0, 0, 0), width=4)
    for x, y in treated_pts:
        draw.ellipse([x - 4, y - 4, x + 4, y + 4], fill=(0, 0, 0))

    img.save(path, format="PNG")


def init_project(
    dest_dir: Path,
    *,
    template: str = "research",
    force: bool = False,
) -> dict[str, Any]:
    if template not in ("research", "zh-research", "incident"):
        raise ValueError(
            f"Unknown starter template {template!r}. Expected 'research', 'zh-research', or 'incident'."
        )

    target = Path(dest_dir).resolve()
    memo_path = target / "memo.md"
    if memo_path.exists() and not force:
        raise FileExistsError(f"{memo_path} already exists (pass --force to overwrite).")

    (target / "data").mkdir(parents=True, exist_ok=True)
    (target / "figures").mkdir(parents=True, exist_ok=True)

    chart_path = target / "figures" / "trajectory.png"
    _draw_starter_chart(chart_path)

    csv_path = target / "data" / "metrics.csv"
    if template == "research":
        csv_path.write_text(
            "variant,split,pass_rate,p99_latency_ms,cost_usd\n"
            "baseline,test,0.642,218.4,0.05\n"
            "guarded,test,0.964,142.1,0.04\n",
            encoding="utf-8",
        )
        bib_path = target / "references.bib"
        bib_path.write_text(
            "@book{iso29500,\n"
            "  author = {{ISO/IEC}},\n"
            "  title = {ISO/IEC 29500-1: Office Open XML File Formats},\n"
            "  year = {2016},\n"
            "  publisher = {International Organization for Standardization}\n"
            "}\n",
            encoding="utf-8",
        )
        memo_path.write_text(
            "---\n"
            'title: "System Evaluation Technical Memorandum"\n'
            'subtitle: "Zero-Transcription Metrics, Native Equations, and Verified Figures"\n'
            "---\n\n"
            "::: {.memo-meta}\n"
            "Engineering Briefing · Compiled with memo-docx · SHA-256 Verified Data Inputs\n"
            ":::\n\n"
            "::: {.abstract}\n"
            "**Abstract**: Enforcing contract-driven compilation raises test-split pass rate from "
            "{{csv:data/metrics.csv:variant=baseline,split=test:pass_rate:pct1}} to "
            "{{csv:data/metrics.csv:variant=guarded,split=test:pass_rate:pct1}} while cutting P99 latency to "
            "{{csv:data/metrics.csv:variant=guarded,split=test:p99_latency_ms:num1}} ms [@iso29500].\n"
            ":::\n\n"
            "# 1. Objective and Tail-Latency Bound\n\n"
            "We bound the 99th-percentile service latency $L_{99}$ under batch size $B$ in @eq:bound:\n\n"
            "$$ L_{99}(B) = \\tau_0 + \\gamma B \\log_2(1 + N) $$ {#eq:bound}\n\n"
            "Compute budget remains under $100/run ($1,200/yr annualized) across offline validation runs.\n\n"
            "# 2. Empirical Results\n\n"
            "@tbl:metrics and @fig:traj summarize test-split performance.\n\n"
            "```csv-table\n"
            "source: data/metrics.csv\n"
            'caption: "Table 1: Test-Split Evaluation Summary"\n'
            "label: metrics\n"
            'note: "Metrics bound directly from SHA-256 verified data/metrics.csv."\n'
            "where:\n"
            "  split: test\n"
            "columns: [variant, pass_rate, p99_latency_ms, cost_usd]\n"
            "headers: [Variant, Pass Rate, P99 Latency (ms), Cost ($)]\n"
            "formats:\n"
            "  pass_rate: pct1\n"
            "  p99_latency_ms: num1\n"
            "  cost_usd: num2\n"
            "```\n\n"
            "![Convergence trajectory across evaluation checkpoints.](figures/trajectory.png){#fig:traj}\n\n"
            "# References\n",
            encoding="utf-8",
        )
    elif template == "zh-research":
        csv_path.write_text(
            "variant,split,pass_rate,p99_latency_ms,cost_usd\n"
            "基线策略,样本外,0.642,218.4,0.05\n"
            "门禁加固策略,样本外,0.964,142.1,0.04\n",
            encoding="utf-8",
        )
        bib_path = target / "references.bib"
        bib_path.write_text(
            "@book{iso29500,\n"
            "  author = {{ISO/IEC}},\n"
            "  title = {ISO/IEC 29500-1: Office Open XML File Formats},\n"
            "  year = {2016},\n"
            "  publisher = {International Organization for Standardization}\n"
            "}\n",
            encoding="utf-8",
        )
        memo_path.write_text(
            "---\n"
            'title: "系统评测与尾延迟预算技术备忘录"\n'
            'subtitle: "SHA-256 数据零手抄直连、原生 OMML 公式与国标三线表"\n'
            "---\n\n"
            "::: {.memo-meta}\n"
            "量化与工程基建简报 · memo-docx 确定性编译 · SHA-256 数据校验锁定\n"
            ":::\n\n"
            "::: {.abstract}\n"
            "**摘要**：引入契约化编译门禁后，样本外通过率由 "
            "{{csv:data/metrics.csv:variant=基线策略,split=样本外:pass_rate:pct1}} 提升至 "
            "{{csv:data/metrics.csv:variant=门禁加固策略,split=样本外:pass_rate:pct1}}，同时 P99 尾延迟收敛至 "
            "{{csv:data/metrics.csv:variant=门禁加固策略,split=样本外:p99_latency_ms:num1}} ms [@iso29500]。\n"
            ":::\n\n"
            "# 1. 尾延迟上界模型\n\n"
            "批大小 $B$ 下的 99 分位服务延迟 $L_{99}$ 满足 @eq:bound 所示上界：\n\n"
            "$$ L_{99}(B) = \\tau_0 + \\gamma B \\log_2(1 + N) $$ {#eq:bound}\n\n"
            "单轮离线评测算力成本控制在 $100 以内，年化预算低于 $1,200。\n\n"
            "# 2. 样本外实证对比\n\n"
            "@tbl:metrics 与 @fig:traj 汇总了样本外评估结果。\n\n"
            "```csv-table\n"
            "source: data/metrics.csv\n"
            'caption: "样本外评测核心指标汇总"\n'
            "label: metrics\n"
            'note: "表中数据由 SHA-256 校验后的 data/metrics.csv 自动绑定注入。"\n'
            "where:\n"
            "  split: 样本外\n"
            "columns: [variant, pass_rate, p99_latency_ms, cost_usd]\n"
            "headers: [评测方案, 通过率, P99 延迟 (ms), 单轮成本 ($)]\n"
            "formats:\n"
            "  pass_rate: pct1\n"
            "  p99_latency_ms: num1\n"
            "  cost_usd: num2\n"
            "```\n\n"
            "![各检查点收敛轨迹对比](figures/trajectory.png){#fig:traj}\n\n"
            "# 参考文献\n",
            encoding="utf-8",
        )
    else:
        csv_path.write_text(
            "phase,error_rate,p99_ms,mitigation\n"
            "pre_patch,0.084,912.0,Unbounded KV allocation\n"
            "post_patch,0.002,138.5,Paged block cap + admission guard\n",
            encoding="utf-8",
        )
        bib_path = target / "references.bib"
        bib_path.write_text(
            "@misc{sre2025,\n"
            "  author = {{Platform Reliability Team}},\n"
            "  title = {Inference Cluster Tail-Latency Playbook},\n"
            "  year = {2025}\n"
            "}\n",
            encoding="utf-8",
        )
        memo_path.write_text(
            "---\n"
            'title: "Production Incident Postmortem and Remediation RFC"\n'
            'subtitle: "Root-Cause Forensics and Verified Recovery Metrics"\n'
            "---\n\n"
            "::: {.abstract}\n"
            "**Summary**: Admission capping reduced tail error rate from "
            "{{csv:data/metrics.csv:phase=pre_patch:error_rate:pct1}} to "
            "{{csv:data/metrics.csv:phase=post_patch:error_rate:pct1}} and P99 latency to "
            "{{csv:data/metrics.csv:phase=post_patch:p99_ms:num1}} ms [@sre2025].\n"
            ":::\n\n"
            "# 1. Root Cause Model\n\n"
            "Peak memory footprint $M(B, L)$ scales linearly with active sequence length $L$ in @eq:mem:\n\n"
            "$$ M(B, L) = 2 B L n_{\\text{kv}} d_h $$ {#eq:mem}\n\n"
            "# 2. Recovery Verification\n\n"
            "See @tbl:incident and @fig:traj for pre- versus post-patch telemetry.\n\n"
            "```csv-table\n"
            "source: data/metrics.csv\n"
            'caption: "Table 1: Pre- and Post-Patch Cluster Telemetry"\n'
            "label: incident\n"
            "columns: [phase, error_rate, p99_ms, mitigation]\n"
            "headers: [Phase, Error Rate, P99 (ms), Mitigation]\n"
            "formats:\n"
            "  error_rate: pct2\n"
            "  p99_ms: num1\n"
            "```\n\n"
            "![Cluster recovery trajectory after paged admission cap.](figures/trajectory.png){#fig:traj}\n\n"
            "# References\n",
            encoding="utf-8",
        )

    digest = hashlib.sha256(csv_path.read_bytes()).hexdigest()[:16]
    hashes_path = target / "hashes.json"
    hashes_path.write_text(
        json.dumps({"data/metrics.csv": digest}, indent=2) + "\n",
        encoding="utf-8",
    )

    def _q(path: Path) -> str:
        text = str(path)
        return f'"{text}"' if " " in text else text

    default_csl = "zh-gbt7714" if template == "zh-research" else "en-numeric"
    return {
        "directory": str(target),
        "template": template,
        "files": [
            str(memo_path),
            str(csv_path),
            str(hashes_path),
            str(bib_path),
            str(chart_path),
        ],
        "next_command": (
            f"memo-docx compile {_q(memo_path)} --bibliography {_q(bib_path)} "
            f"--csl {default_csl} --toc --verify-hashes {_q(hashes_path)}"
        ),
    }


def _skill_bundle_source_dir() -> Path:
    bundled = ASSETS_DIR / "skill"
    if (bundled / "SKILL.md").is_file():
        return bundled
    if (REPO_ROOT / "SKILL.md").is_file():
        return REPO_ROOT
    raise FileNotFoundError("Bundled SKILL.md assets were not found in package or repository root.")


def sync_bundled_skill_assets() -> Path:
    dst = ASSETS_DIR / "skill"
    (dst / "references").mkdir(parents=True, exist_ok=True)
    (dst / "scripts").mkdir(parents=True, exist_ok=True)

    shutil.copy2(REPO_ROOT / "SKILL.md", dst / "SKILL.md")
    for ref_md in sorted((REPO_ROOT / "references").glob("*.md")):
        shutil.copy2(ref_md, dst / "references" / ref_md.name)
    shutil.copy2(REPO_ROOT / "scripts" / "memo_docx_cli.py", dst / "scripts" / "memo_docx_cli.py")
    return dst


def _copy_skill_bundle_to_dir(src_root: Path, out_dir: Path) -> list[str]:
    (out_dir / "references").mkdir(parents=True, exist_ok=True)
    (out_dir / "scripts").mkdir(parents=True, exist_ok=True)

    installed: list[str] = []
    shutil.copy2(src_root / "SKILL.md", out_dir / "SKILL.md")
    installed.append(str(out_dir / "SKILL.md"))

    for ref_md in sorted((src_root / "references").glob("*.md")):
        dst_ref = out_dir / "references" / ref_md.name
        shutil.copy2(ref_md, dst_ref)
        installed.append(str(dst_ref))

    cli_helper = src_root / "scripts" / "memo_docx_cli.py"
    if cli_helper.is_file():
        dst_helper = out_dir / "scripts" / "memo_docx_cli.py"
        shutil.copy2(cli_helper, dst_helper)
        installed.append(str(dst_helper))
    return installed


def install_skill(
    *,
    target: str = "agents",
    global_install: bool = False,
    dest: Path | None = None,
) -> dict[str, Any]:
    src_root = _skill_bundle_source_dir()
    base = Path.home() if global_install else Path.cwd()

    if dest is not None:
        out_dir = Path(dest).resolve()
        installed = _copy_skill_bundle_to_dir(src_root, out_dir)
        return {
            "skill_dir": str(out_dir),
            "installed_dirs": [str(out_dir)],
            "target": "custom",
            "global": global_install,
            "installed_files": installed,
        }

    if target == "auto":
        detected_dirs: list[Path] = []
        detected_targets: list[str] = []
        for name, (rel_local, rel_global) in SKILL_TARGETS.items():
            rel = rel_global if global_install else rel_local
            harness_root = base / Path(rel).parts[0]
            if harness_root.is_dir():
                detected_targets.append(name)
                detected_dirs.append((base / rel).resolve())
        if not detected_dirs:
            rel_default = SKILL_TARGETS["agents"][1 if global_install else 0]
            detected_targets = ["agents"]
            detected_dirs = [(base / rel_default).resolve()]

        all_installed: list[str] = []
        for d in detected_dirs:
            all_installed.extend(_copy_skill_bundle_to_dir(src_root, d))
        return {
            "skill_dir": str(detected_dirs[0]),
            "installed_dirs": [str(d) for d in detected_dirs],
            "detected_targets": detected_targets,
            "target": "auto",
            "global": global_install,
            "installed_files": all_installed,
        }

    if target not in SKILL_TARGETS:
        expected = (*SKILL_TARGETS, "auto")
        raise ValueError(f"Unknown skill target {target!r}. Expected one of {expected}.")

    rel_local, rel_global = SKILL_TARGETS[target]
    out_dir = (base / (rel_global if global_install else rel_local)).resolve()
    installed = _copy_skill_bundle_to_dir(src_root, out_dir)
    return {
        "skill_dir": str(out_dir),
        "installed_dirs": [str(out_dir)],
        "target": target,
        "global": global_install,
        "installed_files": installed,
    }


def build_hash_manifest(
    targets: Sequence[Path],
    *,
    output_path: Path | None = None,
    base_dir: Path | None = None,
    prefix_len: int = 16,
) -> dict[str, Any]:
    if not (8 <= prefix_len <= 64):
        raise ValueError(f"prefix_len must be between 8 and 64, got {prefix_len}")

    if base_dir is not None:
        root = Path(base_dir).resolve()
    elif output_path is not None:
        root = Path(output_path).resolve().parent
    else:
        root = Path.cwd().resolve()

    collected: list[Path] = []
    for item in targets:
        p = Path(item).resolve()
        if not p.exists():
            raise FileNotFoundError(f"Artifact path not found: {item}")
        if p.is_dir():
            collected.extend(sorted(f for f in p.rglob("*.csv") if f.is_file()))
        else:
            collected.append(p)

    if not collected:
        raise ValueError("No files matched for hash manifest generation.")

    manifest: dict[str, str] = {}
    for fpath in sorted(dict.fromkeys(collected)):
        if not fpath.is_relative_to(root):
            raise ValueError(f"File {fpath} lies outside base directory {root}; pass --base-dir.")
        rel_key = fpath.relative_to(root).as_posix()
        manifest[rel_key] = hashlib.sha256(fpath.read_bytes()).hexdigest()[:prefix_len]

    if output_path is not None:
        out = Path(output_path).resolve()
        out.parent.mkdir(parents=True, exist_ok=True)
        out.write_text(json.dumps(manifest, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
        return {"manifest_path": str(out), "base_dir": str(root), "hashes": manifest}

    return {"manifest_path": None, "base_dir": str(root), "hashes": manifest}
