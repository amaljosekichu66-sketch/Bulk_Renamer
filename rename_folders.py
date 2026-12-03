r"""
Bulk-rename CRM ID folders to "<CRM ID> - <email>".

Excel layout (first sheet):
    Column A = current folder name (CRM ID)
    Column B = email address to append
A header row is fine; it is skipped automatically if it doesn't match a folder.

Usage:
    python rename_folders.py "mapping.xlsx" --root "folder"                  # preview only
    python rename_folders.py "mapping.xlsx" --root "folder" --apply          # rename in place
    python rename_folders.py "mapping.xlsx" --root "folder" --out "output"   # preview a copy
    python rename_folders.py "mapping.xlsx" --root "folder" --out "output" --apply

With --out, each folder is COPIED into the output folder under its new name and
the originals in --root are left untouched.

For a point-and-click version, run rename_gui.py.
"""

import argparse
import csv
import shutil
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path

from openpyxl import load_workbook

SEPARATOR = " - "
INVALID_CHARS = '<>:"/\\|?*'
LOG_DIR = Path(__file__).parent / "logs"


@dataclass
class Result:
    root: Path
    out_dir: Path | None
    applied: bool
    renamed: list = field(default_factory=list)    # (old_name, new_name)
    skipped: list = field(default_factory=list)    # (row_num, crm_id, email, reason)
    untouched: list = field(default_factory=list)  # folder names the Excel never mentions
    log_path: Path | None = None


def cell_to_text(value):
    """Turn an Excel cell into clean text; flag IDs Excel stored as numbers."""
    if value is None:
        return "", False
    if isinstance(value, (int, float)):
        # 19-digit IDs stored as numbers lose their last digits in Excel.
        return str(int(value)), True
    return str(value).strip(), False


def check_paths(excel_path, root, out_dir=None):
    """Raise ValueError with a readable message if the inputs can't be used."""
    if not excel_path.is_file():
        raise ValueError(f"Excel file not found:\n{excel_path}")
    if not root.is_dir():
        raise ValueError(f"Source folder not found:\n{root}")
    if out_dir is not None:
        if not out_dir.is_dir():
            raise ValueError(f"Output folder not found:\n{out_dir}")
        if out_dir.resolve() == root.resolve():
            raise ValueError("The output folder must be different from the source folder.")
        if out_dir.resolve().is_relative_to(root.resolve()):
            raise ValueError("The output folder must not be inside the source folder.")


def read_rows(excel_path):
    wb = load_workbook(excel_path, read_only=True, data_only=True)
    try:
        return [tuple(r) for r in wb.worksheets[0].iter_rows(min_col=1, max_col=2, values_only=True)]
    finally:
        wb.close()


def run(excel_path, root, out_dir=None, apply=False, progress=None):
    """Plan (and with apply=True, carry out) the renames. Always writes a log.

    progress, if given, is called as progress(rows_done, rows_total).
    """
    excel_path, root = Path(excel_path), Path(root)
    out_dir = Path(out_dir) if out_dir else None
    check_paths(excel_path, root, out_dir)

    rows = read_rows(excel_path)
    existing = {p.name for p in root.iterdir() if p.is_dir()}
    dest_root = out_dir or root
    result = Result(root=root, out_dir=out_dir, applied=apply)
    seen = set()

    try:
        for row_num, row in enumerate(rows, start=1):
            if progress:
                progress(row_num, len(rows))
            crm_id, numeric = cell_to_text(row[0] if row else None)
            email, _ = cell_to_text(row[1] if len(row) > 1 else None)

            if not crm_id and not email:
                continue
            if not crm_id or not email:
                result.skipped.append((row_num, crm_id, email, "missing ID or email"))
                continue
            if crm_id in seen:
                result.skipped.append((row_num, crm_id, email, "duplicate ID in Excel"))
                continue
            seen.add(crm_id)

            if crm_id not in existing:
                reason = "folder not found"
                if numeric:
                    reason += " (ID stored as a NUMBER in Excel - format column A as Text)"
                result.skipped.append((row_num, crm_id, email, reason))
                continue
            if any(c in email for c in INVALID_CHARS):
                result.skipped.append((row_num, crm_id, email, "email has characters not allowed in folder names"))
                continue

            new_name = f"{crm_id}{SEPARATOR}{email}"
            if (dest_root / new_name).exists():
                result.skipped.append((row_num, crm_id, email, "target folder already exists"))
                continue

            if apply:
                try:
                    if out_dir:
                        shutil.copytree(root / crm_id, out_dir / new_name, copy_function=shutil.copy2)
                    else:
                        (root / crm_id).rename(root / new_name)
                except OSError as e:
                    verb = "copy" if out_dir else "rename"
                    result.skipped.append((row_num, crm_id, email, f"{verb} failed: {e}"))
                    continue
            result.renamed.append((crm_id, new_name))
    finally:
        # Write the log even if something unexpected stops the run part-way,
        # so every change that did happen can be traced or undone.
        result.log_path = write_log(result)

    untouched = sorted(existing - seen)
    result.untouched = [n for n in untouched if SEPARATOR not in n]
    return result


def write_log(result):
    LOG_DIR.mkdir(exist_ok=True)
    kind = "applied" if result.applied else "preview"
    stamp = f"{datetime.now():%Y%m%d_%H%M%S}"
    n = 1
    while True:
        # Never overwrite an earlier log, even for two runs in the same second.
        path = LOG_DIR / f"rename_log_{kind}_{stamp}{'' if n == 1 else f'_{n}'}.csv"
        try:
            f = open(path, "x", newline="", encoding="utf-8")
        except FileExistsError:
            n += 1
            continue
        with f:
            w = csv.writer(f)
            if result.out_dir:
                w.writerow(["# copied from", str(result.root), "to", str(result.out_dir)])
            else:
                w.writerow(["# renamed in", str(result.root)])
            w.writerow(["old_name", "new_name"])
            w.writerows(result.renamed)
        return path


def print_report(result):
    copying = result.out_dir is not None
    if result.applied:
        mode = "COPIED" if copying else "RENAMED"
    else:
        mode = f"WOULD {'COPY' if copying else 'RENAME'} (preview)"

    print(f"\nSource: {result.root}")
    if copying:
        print(f"Output: {result.out_dir}")
    print(f"\n{mode}: {len(result.renamed)}")
    for old, new in result.renamed[:10]:
        print(f"  {old}  ->  {new}")
    if len(result.renamed) > 10:
        print(f"  ... and {len(result.renamed) - 10} more")

    print(f"\nSKIPPED rows: {len(result.skipped)}")
    for row_num, crm_id, email, reason in result.skipped:
        print(f"  row {row_num}: {crm_id!r} / {email!r} -> {reason}")

    print(f"\nFolders with no Excel entry: {len(result.untouched)}")
    for n in result.untouched:
        print(f"  {n}")

    print(f"\nLog written to: {result.log_path}")
    if not result.applied:
        print(f"\nNothing was changed. Re-run with --apply to {'copy' if copying else 'rename'}.")


def main():
    parser = argparse.ArgumentParser(
        description="Rename CRM ID folders to '<CRM ID> - <email>' from an Excel mapping.")
    parser.add_argument("excel", help="Excel file: column A = folder name, column B = email")
    parser.add_argument("--root", required=True, help="folder that contains the CRM ID folders")
    parser.add_argument("--out", help="copy renamed folders here instead of renaming in place")
    parser.add_argument("--apply", action="store_true", help="make the changes (default: preview only)")
    args = parser.parse_args()

    try:
        result = run(args.excel, args.root, args.out, apply=args.apply)
    except ValueError as e:
        parser.exit(1, f"Error: {e}\n")
    print_report(result)


if __name__ == "__main__":
    main()
