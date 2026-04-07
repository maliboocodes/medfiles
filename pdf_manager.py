import os
import hashlib
import shutil
from pathlib import Path
from typing import Optional
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
import fitz  # PyMuPDF


def compute_hash(filepath: str) -> str:
    h = hashlib.sha256()
    with open(filepath, "rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def get_pdf_metadata(filepath: str) -> dict:
    meta = {"pages": None, "title": None, "author": None}
    try:
        doc = fitz.open(filepath)
        meta["pages"] = doc.page_count
        info = doc.metadata
        if info:
            meta["title"] = info.get("title") or None
            meta["author"] = info.get("author") or None
        doc.close()
    except Exception:
        pass
    return meta


def scan_directory(directory: str) -> list[dict]:
    """Scan a directory for PDF files and return file info."""
    files = []
    path = Path(directory)
    for pdf_path in sorted(path.rglob("*.pdf")):
        stat = pdf_path.stat()
        file_hash = compute_hash(str(pdf_path))
        meta = get_pdf_metadata(str(pdf_path))
        files.append({
            "id": str(pdf_path),
            "name": pdf_path.name,
            "path": str(pdf_path),
            "relative_path": str(pdf_path.relative_to(path)),
            "size": stat.st_size,
            "size_human": _human_size(stat.st_size),
            "hash": file_hash,
            "group": "",
            "pages": meta["pages"],
            "title": meta["title"],
            "author": meta["author"],
            "is_duplicate": False,
            "duplicate_of": None,
        })
    return files


def find_duplicates(files: list[dict]) -> list[dict]:
    """Mark duplicate files (same hash). Keeps the first occurrence."""
    seen: dict[str, str] = {}
    for f in files:
        h = f["hash"]
        if h in seen:
            f["is_duplicate"] = True
            f["duplicate_of"] = seen[h]
        else:
            seen[h] = f["path"]
            f["is_duplicate"] = False
            f["duplicate_of"] = None
    return files


def delete_duplicates(files: list[dict]) -> tuple[list[dict], int]:
    """Delete files marked as duplicates. Returns updated list and count deleted."""
    deleted = 0
    kept = []
    for f in files:
        if f["is_duplicate"]:
            try:
                os.remove(f["path"])
                deleted += 1
            except OSError:
                kept.append(f)
        else:
            kept.append(f)
    return kept, deleted


def assign_group(files: list[dict], file_paths: list[str], group_name: str) -> list[dict]:
    """Assign a group name to specified files."""
    path_set = set(file_paths)
    for f in files:
        if f["path"] in path_set:
            f["group"] = group_name
    return files


def auto_group_by_prefix(files: list[dict], min_length: int = 3) -> list[dict]:
    """Auto-group files by common filename prefix."""
    from collections import defaultdict
    groups: dict[str, list] = defaultdict(list)
    for f in files:
        stem = Path(f["name"]).stem.lower()
        # Use first word or first N chars as group key
        parts = stem.replace("-", " ").replace("_", " ").split()
        key = parts[0] if parts else stem[:min_length]
        groups[key].append(f["path"])

    for group_name, paths in groups.items():
        if len(paths) > 1:
            assign_group(files, paths, group_name)
    return files


def rename_files(files: list[dict], file_paths: list[str], pattern: str) -> tuple[list[dict], list[dict]]:
    """
    Rename files matching file_paths using pattern.
    Pattern supports: {name}, {group}, {n} (1-based index), {pages}
    Returns (updated files, list of rename results with old/new names).
    """
    path_set = set(file_paths)
    targets = [f for f in files if f["path"] in path_set]
    results = []

    for idx, f in enumerate(targets, start=1):
        stem = Path(f["name"]).stem
        ext = Path(f["name"]).suffix
        new_stem = pattern.format(
            name=stem,
            group=f["group"] or "ungrouped",
            n=str(idx).zfill(len(str(len(targets)))),
            pages=f["pages"] or "unknown",
        )
        new_name = new_stem + ext
        old_path = Path(f["path"])
        new_path = old_path.parent / new_name

        if old_path == new_path:
            results.append({"old": f["name"], "new": new_name, "status": "unchanged"})
            continue

        # Avoid overwriting existing files
        counter = 1
        candidate = new_path
        while candidate.exists() and candidate != old_path:
            candidate = old_path.parent / f"{new_stem}_{counter}{ext}"
            counter += 1

        try:
            old_path.rename(candidate)
            results.append({"old": f["name"], "new": candidate.name, "status": "renamed"})
            f["path"] = str(candidate)
            f["name"] = candidate.name
            f["id"] = str(candidate)
        except OSError as e:
            results.append({"old": f["name"], "new": new_name, "status": f"error: {e}"})

    return files, results


def export_to_spreadsheet(files: list[dict], output_path: str) -> str:
    """Export file list to an Excel spreadsheet with formatting."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "PDF Files"

    headers = ["File Name", "Group", "Path", "Size", "Pages", "Title", "Author", "Duplicate", "Duplicate Of", "Hash"]
    header_fill = PatternFill("solid", fgColor="2B5797")
    header_font = Font(color="FFFFFF", bold=True)

    for col, header in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=col, value=header)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center")

    dup_fill = PatternFill("solid", fgColor="FFD7D7")
    alt_fill = PatternFill("solid", fgColor="EEF2FF")

    for row_idx, f in enumerate(files, start=2):
        row_fill = dup_fill if f["is_duplicate"] else (alt_fill if row_idx % 2 == 0 else None)
        values = [
            f["name"],
            f["group"] or "",
            f["relative_path"],
            f["size_human"],
            f["pages"],
            f["title"] or "",
            f["author"] or "",
            "Yes" if f["is_duplicate"] else "No",
            Path(f["duplicate_of"]).name if f["duplicate_of"] else "",
            f["hash"][:16] + "...",
        ]
        for col_idx, val in enumerate(values, start=1):
            cell = ws.cell(row=row_idx, column=col_idx, value=val)
            if row_fill:
                cell.fill = row_fill

    # Auto-size columns
    col_widths = [30, 15, 50, 10, 8, 30, 20, 10, 30, 20]
    for col, width in enumerate(col_widths, start=1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(col)].width = width

    # Add summary sheet
    ws2 = wb.create_sheet("Summary")
    total = len(files)
    dupes = sum(1 for f in files if f["is_duplicate"])
    groups = set(f["group"] for f in files if f["group"])

    summary_data = [
        ("Total PDFs", total),
        ("Unique PDFs", total - dupes),
        ("Duplicates", dupes),
        ("Groups", len(groups)),
        ("Group Names", ", ".join(sorted(groups)) or "None"),
    ]
    ws2.column_dimensions["A"].width = 20
    ws2.column_dimensions["B"].width = 50
    for r, (label, value) in enumerate(summary_data, start=1):
        ws2.cell(row=r, column=1, value=label).font = Font(bold=True)
        ws2.cell(row=r, column=2, value=value)

    wb.save(output_path)
    return output_path


def _human_size(size_bytes: int) -> str:
    for unit in ("B", "KB", "MB", "GB"):
        if size_bytes < 1024:
            return f"{size_bytes:.1f} {unit}"
        size_bytes /= 1024
    return f"{size_bytes:.1f} TB"
