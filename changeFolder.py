from pathlib import Path
import shutil
import sys

SOURCE_DIR = Path(r"C:\tmp\mergePdf\SC")
TARGET_PREFIXES = {
    "1": Path(r"C:\tmp\mergePdf\SC_folders\HK"),
    "3": Path(r"C:\tmp\mergePdf\SC_folders\SZ"),
    "4": Path(r"C:\tmp\mergePdf\SC_folders\MO"),
    "5": Path(r"C:\tmp\mergePdf\SC_folders\IR"),
    "6": Path(r"C:\tmp\mergePdf\SC_folders\VN"),
    "7": Path(r"C:\tmp\mergePdf\SC_folders\SH"),
    "8": Path(r"C:\tmp\mergePdf\SC_folders\TH"),
}

DELETE_FOLDERS = [
    Path(r"C:\tmp\mergePdf\SC_folders\HK"),
    Path(r"C:\tmp\mergePdf\SC_folders\SZ"),
    Path(r"C:\tmp\mergePdf\SC_folders\MO"),
    Path(r"C:\tmp\mergePdf\SC_folders\IR"),
    Path(r"C:\tmp\mergePdf\SC_folders\VN"),
    Path(r"C:\tmp\mergePdf\SC_folders\SH"),
    Path(r"C:\tmp\mergePdf\SC_folders\TH"),
]


def cleanup_target_folders() -> None:
    for folder in DELETE_FOLDERS:
        if folder.exists() and folder.is_dir():
            for pdf_file in folder.glob("*.pdf"):
                try:
                    pdf_file.unlink()
                    print(f"Deleted: {pdf_file}")
                except Exception as exc:
                    print(f"Failed to delete {pdf_file}: {exc}")
        else:
            print(f"Creating folder: {folder}")
            folder.mkdir(parents=True, exist_ok=True)


def move_pdfs() -> None:
    if not SOURCE_DIR.exists() or not SOURCE_DIR.is_dir():
        raise FileNotFoundError(f"Source folder not found: {SOURCE_DIR}")

    pdf_files = sorted(SOURCE_DIR.glob("*.pdf"), key=lambda p: p.name)
    if not pdf_files:
        print(f"No PDF files found in {SOURCE_DIR}")
        return

    for pdf_file in pdf_files:
        first_char = pdf_file.name[0]
        target_folder = TARGET_PREFIXES.get(first_char)
        if target_folder is None:
            print(f"Skipping {pdf_file.name}: first character '{first_char}' has no target folder")
            continue

        target_folder.mkdir(parents=True, exist_ok=True)
        target_path = target_folder / pdf_file.name
        try:
            shutil.move(str(pdf_file), str(target_path))
            print(f"Moved {pdf_file.name} -> {target_folder}")
        except Exception as exc:
            print(f"Failed to move {pdf_file.name}: {exc}")


if __name__ == "__main__":
    try:
        cleanup_target_folders()
        move_pdfs()
        print("Done.")
    except Exception as exc:
        print(f"Error: {exc}")
        sys.exit(1)
