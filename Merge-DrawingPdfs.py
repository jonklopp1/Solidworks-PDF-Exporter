import argparse
import csv
import datetime as _dt
import io
import os
import re
import tempfile
import textwrap
from pathlib import Path

from pypdf import PdfWriter
from reportlab.lib.pagesizes import letter
from reportlab.pdfgen import canvas


def check_cancelled():
    signal = os.environ.get("SW_PDF_CANCEL_FILE")
    if signal and os.path.isfile(signal):
        print("Master PDF merge cancelled.")
        raise SystemExit(130)


def natural_key(text):
    parts = re.split(r"(\d+)", text.lower())
    return [int(part) if part.isdigit() else part for part in parts]


def sort_key(path, assembly_base):
    stem = path.stem
    lower_stem = stem.lower()
    lower_assembly = assembly_base.lower()

    if lower_stem.startswith(lower_assembly):
        suffix = stem[len(assembly_base):]
        exact_rank = 0 if suffix in ("", "-", "_", " ") else 1
        return (0, exact_rank, natural_key(suffix), natural_key(stem))

    if re.match(r"^\d{4}-", stem):
        return (1, natural_key(stem))

    if re.match(r"^\d{2}-", stem):
        return (2, natural_key(stem))

    return (3, natural_key(stem))


def read_failed_drawings(path):
    if not path or not path.exists():
        return []

    rows = []
    with path.open("r", encoding="utf-8-sig", newline="") as handle:
        reader = csv.DictReader(handle)
        for row in reader:
            drawing = row.get("DrawingPath", "").strip()
            message = row.get("Message", "").strip()
            if drawing:
                rows.append((Path(drawing).name, message))

    return rows


def read_parts_without_drawings(path):
    if not path or not path.exists():
        return []

    lines = path.read_text(encoding="utf-8-sig", errors="replace").splitlines()
    try:
        blank_index = lines.index("")
        parts = lines[blank_index + 1 :]
    except ValueError:
        parts = lines

    return [line.strip() for line in parts if line.strip()]


def read_assemblies_without_drawings(path):
    return read_parts_without_drawings(path)


def draw_wrapped_line(pdf, text, x, y, max_chars=110, line_height=12, font_name="Helvetica", font_size=8):
    pdf.setFont(font_name, font_size)
    wrapped = textwrap.wrap(text, width=max_chars) or [""]
    for line in wrapped:
        pdf.drawString(x, y, line)
        y -= line_height
    return y


def new_summary_page():
    buffer = io.BytesIO()
    pdf = canvas.Canvas(buffer, pagesize=letter)
    width, height = letter
    return buffer, pdf, width, height


def add_summary_pages(writer, assembly_base, failed_drawings, parts_without_drawings, assemblies_without_drawings):
    buffer, pdf, width, height = new_summary_page()
    left = 42
    y = height - 42
    line_height = 12

    def ensure_space(required=36):
        nonlocal y
        if y < 42 + required:
            pdf.showPage()
            y = height - 42

    pdf.setFont("Helvetica-Bold", 14)
    pdf.drawString(left, y, "Exporter Summary")
    y -= 18
    pdf.setFont("Helvetica", 9)
    pdf.drawString(left, y, f"Assembly: {assembly_base}")
    y -= line_height
    pdf.drawString(left, y, f"Date: {_dt.date.today().isoformat()}")
    y -= line_height
    pdf.drawString(left, y, f"Failed drawing exports: {len(failed_drawings)}")
    y -= line_height
    pdf.drawString(left, y, f"Parts without drawings: {len(parts_without_drawings)}")
    y -= line_height
    pdf.drawString(left, y, f"Assemblies without drawings: {len(assemblies_without_drawings)}")
    y -= 22

    pdf.setFont("Helvetica-Bold", 11)
    pdf.drawString(left, y, "Failed Drawing Exports")
    y -= 14
    if failed_drawings:
        for name, message in failed_drawings:
            ensure_space(36)
            y = draw_wrapped_line(pdf, f"- {name}", left, y, max_chars=100, font_name="Helvetica-Bold", font_size=8)
            if message:
                y = draw_wrapped_line(pdf, f"  {message}", left + 12, y, max_chars=105, font_size=7)
            y -= 2
    else:
        pdf.setFont("Helvetica", 8)
        pdf.drawString(left, y, "None")
        y -= 14

    y -= 8
    ensure_space(36)
    pdf.setFont("Helvetica-Bold", 11)
    pdf.drawString(left, y, "Parts Without Drawings")
    y -= 14
    if parts_without_drawings:
        for part in parts_without_drawings:
            ensure_space(18)
            y = draw_wrapped_line(pdf, f"- {part}", left, y, max_chars=115, font_size=8)
    else:
        pdf.setFont("Helvetica", 8)
        pdf.drawString(left, y, "None")
        y -= 14

    y -= 8
    ensure_space(36)
    pdf.setFont("Helvetica-Bold", 11)
    pdf.drawString(left, y, "Assemblies Without Drawings")
    y -= 14
    if assemblies_without_drawings:
        for assembly in assemblies_without_drawings:
            ensure_space(18)
            y = draw_wrapped_line(pdf, f"- {assembly}", left, y, max_chars=115, font_size=8)
    else:
        pdf.setFont("Helvetica", 8)
        pdf.drawString(left, y, "None")

    pdf.save()
    buffer.seek(0)
    writer.append(buffer)


def main():
    parser = argparse.ArgumentParser(description="Merge drawing PDFs into one ordered package.")
    parser.add_argument("--pdf-folder", required=True)
    parser.add_argument("--assembly-name", required=True)
    parser.add_argument("--output", required=True)
    parser.add_argument("--order-log", required=True)
    parser.add_argument("--failure-log", required=False)
    parser.add_argument("--failed-drawings-log", required=False)
    parser.add_argument("--parts-without-drawings", required=False)
    parser.add_argument("--assemblies-without-drawings", required=False)
    args = parser.parse_args()
    check_cancelled()

    pdf_folder = Path(args.pdf_folder)
    output_path = Path(args.output)
    order_log_path = Path(args.order_log)
    failure_log_path = Path(args.failure_log) if args.failure_log else output_path.with_name("master_pdf_merge_failures.txt")
    failed_drawings_log_path = Path(args.failed_drawings_log) if args.failed_drawings_log else output_path.with_name("pack_and_go_failed_exports.csv")
    parts_without_drawings_path = Path(args.parts_without_drawings) if args.parts_without_drawings else output_path.with_name("parts_without_drawings.txt")
    assemblies_without_drawings_path = Path(args.assemblies_without_drawings) if args.assemblies_without_drawings else output_path.with_name("assemblies_without_drawings.txt")
    assembly_base = Path(args.assembly_name).stem

    if not pdf_folder.is_dir():
        raise SystemExit(f"PDF folder does not exist: {pdf_folder}")

    candidates = []
    for path in pdf_folder.glob("*.pdf"):
        check_cancelled()
        if path.resolve() == output_path.resolve():
            continue

        stem_lower = path.stem.lower()
        if "drawing_package" in stem_lower or "drawing package" in stem_lower:
            continue

        candidates.append(path)

    ordered = sorted(candidates, key=lambda path: sort_key(path, assembly_base))
    if not ordered:
        raise SystemExit(f"No PDFs found to merge in: {pdf_folder}")

    writer = PdfWriter()
    failures = []
    merged = []
    for path in ordered:
        check_cancelled()
        if path.stat().st_size == 0:
            failures.append(f"{path}\tPDF is zero bytes")
            continue

        try:
            writer.append(str(path))
            merged.append(path)
        except Exception as exc:
            failures.append(f"{path}\t{exc}")

    check_cancelled()
    if not merged:
        failure_log_path.write_text("\n".join(failures) + "\n", encoding="utf-8")
        raise SystemExit(f"No PDFs could be merged. See: {failure_log_path}")

    failed_drawings = read_failed_drawings(failed_drawings_log_path)
    parts_without_drawings = read_parts_without_drawings(parts_without_drawings_path)
    assemblies_without_drawings = read_assemblies_without_drawings(assemblies_without_drawings_path)
    add_summary_pages(writer, assembly_base, failed_drawings, parts_without_drawings, assemblies_without_drawings)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    check_cancelled()
    # Publish only a complete package, keeping any previous master intact on cancellation.
    with tempfile.NamedTemporaryFile(dir=output_path.parent, suffix=".tmp", delete=False) as handle:
        staged_path = Path(handle.name)
    try:
        with staged_path.open("wb") as handle:
            writer.write(handle)
        check_cancelled()
        staged_path.replace(output_path)
    finally:
        staged_path.unlink(missing_ok=True)

    if failures:
        failure_log_path.write_text("\n".join(failures) + "\n", encoding="utf-8")
        print(f"WARNING: Some PDFs could not be merged. See: {failure_log_path}")
    elif failure_log_path.exists():
        failure_log_path.unlink()

    today = _dt.date.today().isoformat()
    lines = [
        "Master drawing PDF order",
        f"Assembly: {assembly_base}",
        f"Date: {today}",
        f"Output: {output_path}",
        f"Count: {len(merged)}",
        "",
    ]
    lines.extend(str(path) for path in merged)
    order_log_path.write_text("\n".join(lines) + "\n", encoding="utf-8")

    print(f"Master PDF: {output_path}")
    print(f"Master PDF order: {order_log_path}")
    print(f"Master PDF count: {len(merged)}")


if __name__ == "__main__":
    main()
