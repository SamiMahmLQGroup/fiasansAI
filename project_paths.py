
from pathlib import Path


PROJECT_FOLDER = Path(__file__).resolve().parent
OUTPUT_FOLDER = PROJECT_FOLDER / "output"

# List of input folders
# INPUT_FOLDERS = ["test_input"] # ["input", "input2"]

# Input a list of input folders relative path
def find_input_pdfs(input_folders):
    """Find PDFs within the configured input folders."""
    pdf_files = []

    for folder_name in input_folders:
        input_folder = PROJECT_FOLDER / folder_name

        if not input_folder.is_dir():
            continue

        for file_path in input_folder.rglob("*"):
            if file_path.is_file() and file_path.suffix.lower() == ".pdf":
                # Keep path relative to project, including input folder
                relative_path = file_path.relative_to(PROJECT_FOLDER)
                pdf_files.append(relative_path)

    # Return list of relative paths of all PDFs to be extracted.
    return sorted(pdf_files)


def get_extraction_folder(input_pdf, timestamp):
    """Determine where MinerU should save its output."""
    pdf_path = Path(input_pdf)

    if pdf_path.is_absolute():
        pdf_path = pdf_path.relative_to(PROJECT_FOLDER)

    # Check if a folder and filename exists. Reject path containing '..' (move up parent directory)
    if len(pdf_path.parts) < 2 or ".." in pdf_path.parts:
        raise ValueError(f"PDF is outside configured input folders: {pdf_path}")

    # Returns a single Path object specifying where that PDF's extraction results should go. Does not create the directory
    return (
        OUTPUT_FOLDER
        / "extraction"
        / pdf_path.parent
        / pdf_path.stem
        / timestamp
    )


def get_excel_output_path(run_folder):
    """Determine the Excel filename from the extraction run folder."""
    run_folder = Path(run_folder)

    if not run_folder.is_absolute():
        run_folder = PROJECT_FOLDER / run_folder

    # Example: input/Kidbrooke/2024/2026-11-20_10-30-00
    relative_run = run_folder.relative_to(OUTPUT_FOLDER / "extraction")

    pdf_folder = relative_run.parent
    timestamp = relative_run.name

    excel_filename = f"{pdf_folder.name}_{timestamp}.xlsx"

    return OUTPUT_FOLDER / "excel" / pdf_folder.parent / excel_filename
