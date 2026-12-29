"""Convert DOCX Office Math to MathType OLE and run structural/round-trip checks."""
from __future__ import annotations

import argparse
import json
import os
import re
import shutil
import subprocess
import sys
from pathlib import Path

from fit_equation_preview import fit
from verify_mathtype import verify


def converter_candidates(explicit: str | None) -> list[Path]:
    if explicit:
        return [Path(explicit)]
    candidates = []
    if os.environ.get("MATHTYPE_RS"):
        candidates.append(Path(os.environ["MATHTYPE_RS"]))
    root = Path.home() / ".agents" / "tools" / "mathtype-rs"
    if root.exists():
        candidates.extend(sorted(root.glob("*/mathtype-rs.exe"), reverse=True))
    candidates.append(Path(__file__).resolve().parent.parent / "tools" / "mathtype-rs.exe")
    return candidates


def find_converter(explicit: str | None) -> Path:
    for candidate in converter_candidates(explicit):
        if candidate.is_file():
            return candidate.resolve()
    raise FileNotFoundError(
        "mathtype-rs.exe not found; run install_mathtype_rs.py or pass --converter"
    )


def converter_version(converter: Path) -> str:
    try:
        result = subprocess.run(
            [str(converter), "--version"], capture_output=True, text=True, timeout=15
        )
        version = (result.stdout or result.stderr).strip()
        return version or "unknown"
    except Exception as exc:
        return f"unknown ({exc})"


def run_converter(converter: Path, arguments: list[str], cwd: Path) -> None:
    result = subprocess.run([str(converter), *arguments], cwd=cwd)
    if result.returncode:
        raise RuntimeError(f"mathtype-rs exited with {result.returncode}: {arguments}")


def read_report(candidates: list[Path], destination: Path) -> dict:
    for candidate in candidates:
        if candidate.is_file():
            if candidate.resolve() != destination.resolve():
                shutil.copy2(candidate, destination)
            return json.loads(candidate.read_text(encoding="utf-8-sig"))
    raise FileNotFoundError(f"report.json not found in: {candidates}")


def check_report(report: dict, label: str, allow_loss: bool) -> None:
    failures = report.get("failures", [])
    losses = [
        (x.get("index"), x.get("losses"))
        for x in report.get("entries", [])
        if x.get("losses")
    ]
    total = report.get("total")
    succeeded = report.get("succeeded")
    if failures or report.get("aborted"):
        raise RuntimeError(f"{label} conversion failures: {failures}")
    if total is not None and succeeded is not None and total != succeeded:
        raise RuntimeError(
            f"{label} conversion count mismatch: total={total}, succeeded={succeeded}"
        )
    if losses and not allow_loss:
        raise RuntimeError(f"{label} conversion reported losses: {losses[:20]}")


def export_latex(converter: Path, docx: Path, output: Path, allow_loss: bool) -> dict:
    output.mkdir(parents=True, exist_ok=True)
    run_converter(
        converter,
        [
            "batch-convert",
            str(docx),
            "--to",
            "latex",
            "--mode",
            "export",
            "--out",
            str(output),
            "--json",
        ],
        output,
    )
    report = read_report([output / "report.json"], output / "latex-report.json")
    check_report(report, f"LaTeX export for {docx.name}", allow_loss)
    return report


def natural_key(path: Path) -> list[int | str]:
    return [int(part) if part.isdigit() else part.lower() for part in re.split(r"(\d+)", path.name)]


def compare_latex(source_dir: Path, ole_dir: Path, destination: Path) -> dict:
    source_files = sorted(source_dir.glob("eq*.tex"), key=natural_key)
    ole_files = sorted(ole_dir.glob("eq*.tex"), key=natural_key)
    if len(source_files) != len(ole_files) or not source_files:
        raise RuntimeError(f"LaTeX file count mismatch: {len(source_files)} vs {len(ole_files)}")
    normalize = lambda text: re.sub(r"\s+", "", text)
    exact = normalized = 0
    differences = []
    for index, (source, ole) in enumerate(zip(source_files, ole_files), 1):
        left = source.read_text(encoding="utf-8-sig").strip()
        right = ole.read_text(encoding="utf-8-sig").strip()
        exact += left == right
        if normalize(left) == normalize(right):
            normalized += 1
        else:
            differences.append(f"### {index} ({source.name})\nOMML: {left}\nOLE:  {right}\n")
    destination.write_text("\n".join(differences), encoding="utf-8")
    return {
        "total": len(source_files),
        "exact": exact,
        "whitespace_normalized_equal": normalized,
        "different": len(differences),
        "diff_file": str(destination),
    }


def parse_fits(items: list[str]) -> list[tuple[str, float]]:
    fits = []
    for item in items:
        number, separator, scale_text = item.partition(":")
        if not separator or not number:
            raise SystemExit(f"Invalid --fit {item!r}; expected NUMBER:SCALE")
        try:
            scale = float(scale_text)
        except ValueError:
            raise SystemExit(f"Invalid --fit scale in {item!r}; expected a number")
        if not 0 < scale <= 1:
            raise SystemExit(f"Invalid --fit scale {scale} in {item!r}; expected (0, 1]")
        fits.append((number, scale))
    return fits


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("source", type=Path, help="Input DOCX containing OMML")
    parser.add_argument("output", type=Path, help="New MathType DOCX; must differ from input")
    parser.add_argument("--converter", help="Path to mathtype-rs.exe or MATHTYPE_RS")
    parser.add_argument("--size", type=float, default=10.5, help="Equation size in points")
    parser.add_argument("--dpi", type=int, default=600, help="Preview resolution")
    parser.add_argument("--report-dir", type=Path)
    parser.add_argument("--fit", action="append", default=[], metavar="NUMBER:SCALE")
    parser.add_argument("--allow-loss", action="store_true", help="Allow reported conversion losses")
    parser.add_argument("--skip-roundtrip", action="store_true")
    parser.add_argument(
        "--normalize-spaces",
        action="store_true",
        help="Clean NBSP/thin/zero-width spaces and '~' in w:t (prevents small circles)",
    )
    parser.add_argument(
        "--scale-previews",
        action="store_true",
        help="Crop preview margins and cap inline preview height to paragraph line spacing",
    )
    parser.add_argument("--render-pdf", type=Path, help="Also export PDF via Word and run layout checks")
    parser.add_argument("--preview-dir", type=Path, help="Page PNG directory for --render-pdf")
    parser.add_argument("--probe", action="append", default=[], help="Expected text for --render-pdf")
    args = parser.parse_args()

    source, output = args.source.resolve(), args.output.resolve()
    if not source.is_file():
        raise SystemExit(f"Input not found: {source}")
    if source == output:
        raise SystemExit("Output must differ from input; the source is never overwritten")
    if args.size <= 0 or args.dpi <= 0:
        raise SystemExit("--size and --dpi must be positive")
    fits = parse_fits(args.fit)

    report_dir = (args.report_dir or output.parent / f"{output.stem}-report").resolve()
    report_dir.mkdir(parents=True, exist_ok=True)
    output.parent.mkdir(parents=True, exist_ok=True)
    converter = find_converter(args.converter)
    version = converter_version(converter)
    print(f"Converter: {converter} ({version})")

    run_converter(
        converter,
        [
            "batch-convert",
            str(source),
            "--to",
            "ole",
            "--mode",
            "replace",
            "--out",
            str(output),
            "--size",
            str(args.size),
            "--dpi",
            str(args.dpi),
            "--json",
        ],
        report_dir,
    )
    conversion = read_report(
        [report_dir / "report.json", output.parent / "report.json"],
        report_dir / "conversion-report.json",
    )
    check_report(conversion, "MathType", args.allow_loss)

    postprocess = {}
    if args.normalize_spaces:
        from normalize_text_spaces import normalize_docx

        postprocess["spaces"] = normalize_docx(output, output, in_place=True)
    if args.scale_previews:
        from scale_previews import process_docx as scale_docx

        postprocess["previews"] = scale_docx(
            output, output, in_place=True, base_size=args.size, dpi=args.dpi
        )
    for number, scale in fits:
        fit(output, number, scale)
    stats = verify(source, output)
    (report_dir / "structure-report.json").write_text(
        json.dumps(stats, ensure_ascii=False, indent=2), encoding="utf-8"
    )
    if not stats["passed"]:
        raise SystemExit(f"MathType structure verification failed: {stats}")

    comparison = None
    if not args.skip_roundtrip:
        export_latex(converter, source, report_dir / "source-latex", args.allow_loss)
        export_latex(converter, output, report_dir / "ole-latex", args.allow_loss)
        comparison = compare_latex(
            report_dir / "source-latex",
            report_dir / "ole-latex",
            report_dir / "roundtrip-diff.txt",
        )

    render_stats = None
    render_error = None
    if args.render_pdf:
        try:
            from render_and_check import render_document

            render_stats = render_document(
                output,
                args.render_pdf.resolve(),
                args.preview_dir.resolve() if args.preview_dir else None,
                probes=args.probe,
            )
            (report_dir / "render-report.json").write_text(
                json.dumps(render_stats, ensure_ascii=False, indent=2), encoding="utf-8"
            )
        except Exception as exc:
            render_error = str(exc)

    summary = {
        "source": str(source),
        "output": str(output),
        "converter_version": version,
        "conversion_total": conversion.get("total"),
        "conversion_succeeded": conversion.get("succeeded"),
        "structure": stats,
        "roundtrip": comparison,
        "postprocess": postprocess,
        "render": render_stats,
        "render_error": render_error,
        "activation_tested": False,
    }
    (report_dir / "summary.json").write_text(
        json.dumps(summary, ensure_ascii=False, indent=2), encoding="utf-8"
    )
    print(json.dumps(summary, ensure_ascii=False, indent=2))
    print(f"Output: {output}")
    print(f"Reports: {report_dir}")
    if render_error:
        raise SystemExit(f"Word render/layout check failed: {render_error}")
    if render_stats is not None and not render_stats.get("passed"):
        raise SystemExit("Word render/layout check failed; see render-report.json")


if __name__ == "__main__":
    try:
        main()
    except Exception as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        raise SystemExit(1)
