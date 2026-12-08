"""Command-line interface for doc2txt."""

from __future__ import annotations

import argparse
import json
import os
import sys
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
from pathlib import Path
from typing import Sequence

from doc2txt import __version__
from doc2txt.converters import (
    LEGACY_COM_EXTS,
    SUPPORTED_EXTS,
    SUPPORTED_SHEET_EXTS,
    SUPPORTED_TEXT_EXTS,
    ConversionResult,
    convert_file,
    convert_to_stdout_text,
)


def _configure_stdio() -> None:
    """Ensure UTF-8 output on Windows consoles without crashing on unencodable chars."""
    for stream in (sys.stdout, sys.stderr):
        reconfigure = getattr(stream, "reconfigure", None)
        if callable(reconfigure):
            try:
                reconfigure(encoding="utf-8", errors="replace")
            except Exception:  # noqa: BLE001
                pass


def _parse_ext_filter(raw: str | None) -> set[str]:
    """Parse --ext comma-separated extension list into normalized lowercase '.ext' set."""
    if not raw:
        return set(SUPPORTED_EXTS)
    selected: set[str] = set()
    for part in raw.split(","):
        ext = part.strip().lower()
        if not ext:
            continue
        if not ext.startswith("."):
            ext = f".{ext}"
        if ext not in SUPPORTED_EXTS:
            supported_list = ", ".join(sorted(SUPPORTED_EXTS))
            raise argparse.ArgumentTypeError(
                f"Unsupported extension '{ext}'. Supported: {supported_list}"
            )
        selected.add(ext)
    if not selected:
        raise argparse.ArgumentTypeError("No valid extensions specified in --ext.")
    return selected


def _discover_targets(
    inputs: Sequence[str],
    recursive: bool,
    allowed_exts: set[str],
) -> tuple[list[tuple[Path, Path | None]], list[str]]:
    """Collect (file_path, base_root) pairs from file/folder arguments."""
    discovered: list[tuple[Path, Path | None]] = []
    seen: set[Path] = set()
    missing: list[str] = []

    for raw in inputs:
        p = Path(raw).expanduser()
        if not p.exists():
            missing.append(raw)
            continue

        resolved = p.resolve()
        if resolved.is_file():
            if (
                not resolved.name.startswith("~$")
                and resolved.suffix.lower() in allowed_exts
                and resolved not in seen
            ):
                seen.add(resolved)
                discovered.append((resolved, None))
            continue

        if resolved.is_dir():
            iterator = resolved.rglob("*") if recursive else resolved.iterdir()
            for item in sorted(iterator):
                if not item.is_file():
                    continue
                if item.name.startswith("~$"):
                    continue
                if item.suffix.lower() not in allowed_exts:
                    continue
                item_resolved = item.resolve()
                if item_resolved not in seen:
                    seen.add(item_resolved)
                    discovered.append((item_resolved, resolved))

    return discovered, missing


def build_parser() -> argparse.ArgumentParser:
    """Create the CLI argument parser."""
    default_workers = min(8, os.cpu_count() or 4)
    parser = argparse.ArgumentParser(
        prog="doc2txt",
        description=(
            "Convert Office/web documents (.docx, .docm, .dotx, .dotm, .odt, .ott, .rtf, .pdf, "
            ".html, .htm, .mht, .mhtml, .epub, .doc, .dot), presentations (.pptx, .pptm, .ppsx, "
            ".ppsm, .potx, .potm, .odp, .otp, .ppt, .pps, .pot), emails (.msg, .oft, .eml), "
            "Windows binaries (.dll PE/.NET), and IBM i / JVM / enterprise source files (.lf, .pf, "
            ".dspf, .prtf, .rpg, .rpgle, .sqlrpgle, .clp, .clle, .cbl, .java, .sql, .xml, ...) "
            "to .txt, and spreadsheets (.xlsx, .xlsm, .xltx, .xltm, .xls, .xlt, .xlsb, .ods, "
            ".ots, .tsv) to .csv."
        ),
        epilog=(
            "Examples:\n"
            "  doc2txt                         Open the graphical interface (GUI)\n"
            "  doc2txt --gui                   Open the graphical interface (GUI)\n"
            "  doc2txt .                       Convert all supported files in current folder\n"
            '  doc2txt "C:\\Docs" -r            Recursively convert all files in folder\n'
            '  doc2txt "C:\\Docs" -r -o out     Save outputs into out\\ preserving subfolders\n'
            "  doc2txt report.docx data.xlsx   Convert specific files\n"
            "  doc2txt . --ext docx,xlsx --bom Convert only docx/xlsx with UTF-8 BOM on CSVs"
        ),
        formatter_class=argparse.RawDescriptionHelpFormatter,
    )
    parser.add_argument(
        "inputs",
        nargs="*",
        help="File(s) or folder(s) to convert (omit or pass --gui to open the GUI).",
    )
    parser.add_argument(
        "-r",
        "--recursive",
        action="store_true",
        help="Scan folders recursively.",
    )
    parser.add_argument(
        "-o",
        "--output",
        type=Path,
        default=None,
        help="Output directory (defaults to each source file's directory).",
    )
    parser.add_argument(
        "-w",
        "--workers",
        type=int,
        default=default_workers,
        help=f"Parallel worker threads for non-COM formats (default: {default_workers}).",
    )
    parser.add_argument(
        "--ext",
        type=str,
        default=None,
        help="Comma-separated extensions to include, e.g. --ext docx,xlsx",
    )
    parser.add_argument(
        "--skip-existing",
        action="store_true",
        help="Skip conversion if target output file(s) already exist.",
    )
    parser.add_argument(
        "--bom",
        action="store_true",
        help="Write CSV files with UTF-8 BOM (utf-8-sig) for Excel compatibility.",
    )
    parser.add_argument(
        "--delete-original",
        "--deleteOriginal",
        dest="delete_original",
        action="store_true",
        help="Delete each original file after successful conversion.",
    )
    parser.add_argument(
        "--dry-run",
        action="store_true",
        help="List files that would be converted without writing any files.",
    )
    parser.add_argument(
        "-q",
        "--quiet",
        action="store_true",
        help="Suppress per-file output; print only errors and final summary.",
    )
    parser.add_argument(
        "--gui",
        action="store_true",
        help="Open the graphical interface.",
    )
    parser.add_argument(
        "--stdout",
        action="store_true",
        help="Print converted content directly to stdout without writing output files.",
    )
    parser.add_argument(
        "--json",
        action="store_true",
        help="Emit machine-readable JSON output (conversion, --dry-run, or --list-exts).",
    )
    parser.add_argument(
        "--list-exts",
        action="store_true",
        help="List all supported file extensions and exit.",
    )
    parser.add_argument(
        "--version",
        action="version",
        version=f"%(prog)s {__version__}",
    )
    return parser


def _print_supported_extensions(as_json: bool) -> int:
    """Print supported file extensions in human-readable or JSON format."""
    if as_json:
        payload = {
            "text": sorted(SUPPORTED_TEXT_EXTS),
            "sheets": sorted(SUPPORTED_SHEET_EXTS),
            "legacy_com": sorted(LEGACY_COM_EXTS),
            "all": sorted(SUPPORTED_EXTS),
        }
        print(json.dumps(payload, ensure_ascii=False, indent=2))
        return 0

    print(f"Text (-> .txt): {', '.join(sorted(SUPPORTED_TEXT_EXTS))}")
    print(f"Spreadsheets (-> .csv): {', '.join(sorted(SUPPORTED_SHEET_EXTS))}")
    print(f"Legacy COM (Windows Office): {', '.join(sorted(LEGACY_COM_EXTS))}")
    print(f"Total: {len(SUPPORTED_EXTS)} extensions")
    return 0


def _run_stdout_mode(targets: list[tuple[Path, Path | None]], missing: list[str]) -> int:
    """Convert targets and write extracted text/CSV directly to stdout."""
    err_count = len(missing)
    multi = len(targets) > 1
    chunks: list[str] = []

    for src, _ in targets:
        try:
            text = convert_to_stdout_text(src)
            if multi:
                chunks.append(f"=== {src} ===\n{text}")
            else:
                chunks.append(text)
        except Exception as exc:  # noqa: BLE001
            err_count += 1
            print(f"[FAIL] {src}: {exc}", file=sys.stderr)

    if chunks:
        output = "\n\n".join(chunks)
        print(output)
    return 0 if err_count == 0 else 1


def main(argv: Sequence[str] | None = None) -> int:
    """Entry point for doc2txt and d2t CLI commands."""
    _configure_stdio()
    parser = build_parser()
    args = parser.parse_args(argv)

    if args.list_exts:
        return _print_supported_extensions(args.json)

    if args.stdout and args.delete_original:
        parser.error("--delete-original cannot be combined with --stdout")

    if args.gui or not args.inputs:
        from doc2txt.gui import launch_gui

        return launch_gui(initial_args=args)

    try:
        allowed_exts = _parse_ext_filter(args.ext)
    except argparse.ArgumentTypeError as exc:
        parser.error(str(exc))

    if args.workers < 1:
        parser.error("--workers must be >= 1")

    targets, missing = _discover_targets(args.inputs, args.recursive, allowed_exts)
    if not args.json:
        for m in missing:
            print(f"[ERROR] Path not found: {m}", file=sys.stderr)

    if not targets:
        if args.json:
            payload = {
                "status": "error" if missing else "ok",
                "elapsed_seconds": 0.0,
                "counts": {
                    "converted": 0,
                    "skipped": 0,
                    "failed": 0,
                    "deleted": 0,
                    "missing": len(missing),
                },
                "missing": missing,
                "results": [],
            }
            print(json.dumps(payload, ensure_ascii=False, indent=2))
            return 1 if missing else 0
        if missing:
            return 1
        if not args.quiet:
            print("No matching supported files found.")
        return 0

    out_dir = args.output.expanduser().resolve() if args.output else None

    if args.dry_run:
        if args.json:
            payload = {
                "status": "error" if missing else "ok",
                "dry_run": True,
                "count": len(targets),
                "missing": missing,
                "files": [str(src) for src, _ in targets],
            }
            print(json.dumps(payload, ensure_ascii=False, indent=2))
            return 1 if missing else 0
        suffix = " (would delete original)" if args.delete_original else ""
        for src, _ in targets:
            print(f"[DRY-RUN] {src}{suffix}")
        print(f"Found {len(targets)} file(s) to convert.")
        return 1 if missing else 0

    if args.stdout:
        return _run_stdout_mode(targets, missing)

    start = time.perf_counter()
    results: list[ConversionResult] = []

    com_targets = [(src, root) for src, root in targets if src.suffix.lower() in LEGACY_COM_EXTS]
    fast_targets = [(src, root) for src, root in targets if src.suffix.lower() not in LEGACY_COM_EXTS]

    if fast_targets:
        worker_count = min(args.workers, len(fast_targets))
        if worker_count == 1:
            for src, root in fast_targets:
                results.append(
                    convert_file(
                        src,
                        out_dir=out_dir,
                        base_root=root,
                        skip_existing=args.skip_existing,
                        bom=args.bom,
                        delete_original=args.delete_original,
                    )
                )
        else:
            with ThreadPoolExecutor(max_workers=worker_count) as pool:
                future_map = {
                    pool.submit(
                        convert_file,
                        src,
                        out_dir=out_dir,
                        base_root=root,
                        skip_existing=args.skip_existing,
                        bom=args.bom,
                        delete_original=args.delete_original,
                    ): src
                    for src, root in fast_targets
                }
                for fut in as_completed(future_map):
                    results.append(fut.result())

    # Legacy .doc/.ppt COM automation runs sequentially to prevent Office COM contention.
    for src, root in com_targets:
        results.append(
            convert_file(
                src,
                out_dir=out_dir,
                base_root=root,
                skip_existing=args.skip_existing,
                bom=args.bom,
                delete_original=args.delete_original,
            )
        )

    ok_count = 0
    skip_count = 0
    err_count = len(missing)
    deleted_count = 0

    results.sort(key=lambda r: str(r.source))
    for res in results:
        if res.status == "ok":
            ok_count += 1
            if res.deleted_original:
                deleted_count += 1
            if not args.quiet and not args.json:
                outs = ", ".join(p.name for p in res.outputs)
                del_note = " (deleted original)" if res.deleted_original else ""
                print(f"[OK] {res.source} -> {outs}{del_note}")
        elif res.status == "skipped":
            skip_count += 1
            if not args.quiet and not args.json:
                print(f"[SKIP] {res.source}")
        else:
            err_count += 1
            if not args.json:
                print(f"[FAIL] {res.source}: {res.error}", file=sys.stderr)

    elapsed = time.perf_counter() - start
    if args.json:
        payload = {
            "status": "ok" if err_count == 0 else "error",
            "elapsed_seconds": round(elapsed, 3),
            "counts": {
                "converted": ok_count,
                "skipped": skip_count,
                "failed": err_count - len(missing),
                "deleted": deleted_count,
                "missing": len(missing),
            },
            "missing": missing,
            "results": [
                {
                    "source": str(r.source),
                    "status": r.status,
                    "outputs": [str(p) for p in r.outputs],
                    "error": r.error,
                    "deleted_original": r.deleted_original,
                }
                for r in results
            ],
        }
        print(json.dumps(payload, ensure_ascii=False, indent=2))
        return 0 if err_count == 0 else 1

    deleted_summary = (
        f", {deleted_count} original(s) deleted" if deleted_count else ""
    )
    print(
        f"Done in {elapsed:.2f}s: {ok_count} converted, {skip_count} skipped, {err_count} failed{deleted_summary}."
    )
    return 0 if err_count == 0 else 1


if __name__ == "__main__":
    raise SystemExit(main())
