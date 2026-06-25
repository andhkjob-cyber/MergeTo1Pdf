from datetime import date
from pathlib import Path
import sys

try:
    from PyPDF2 import PdfMerger
except ImportError:
    print("PyPDF2 is required. Install it with: py -m pip install PyPDF2")
    sys.exit(1)


def previous_month_prefix() -> str:
    today = date.today()
    year = today.year
    month = today.month - 1
    if month == 0:
        month = 12
        year -= 1
    return f"{year:04d}{month:02d}"


def merge_pdfs(source_dir: Path, output_file: Path) -> None:
    if not source_dir.exists() or not source_dir.is_dir():
        print(f"Source folder not found, skipping: {source_dir}")
        return

    pdf_files = sorted(source_dir.glob("*.pdf"), key=lambda path: path.name, reverse=True)
    if not pdf_files:
        print(f"No PDF files found in: {source_dir}")
        return

    output_file.parent.mkdir(parents=True, exist_ok=True)

    merger = PdfMerger()
    for pdf_file in pdf_files:
        merger.append(str(pdf_file))
        print(f"Appending: {pdf_file.name}")

    merger.write(str(output_file))
    merger.close()
    print(f"Merged {len(pdf_files)} PDFs into: {output_file}")


def main() -> None:
    prefix = previous_month_prefix()
    source_base = Path(r"C:\tmp\mergePdf\SC_folders")
    output_base = Path(r"C:\tmp\mergePdf\1")

    folder_map = {
        "HK": source_base / "HK",
        "SZ": source_base / "SZ",
        "SH": source_base / "SH",
        "MO": source_base / "MO",
        "TH": source_base / "TH",
        "IR": source_base / "IR",
        "VN": source_base / "VN",
    }

    for code, source_dir in folder_map.items():
        output_file = output_base / f"{prefix} {code}.pdf"
        print(f"Processing {source_dir} -> {output_file}")
        merge_pdfs(source_dir, output_file)


if __name__ == "__main__":
    try:
        main()
    except Exception as exc:
        print(f"Error: {exc}")
        sys.exit(1)
