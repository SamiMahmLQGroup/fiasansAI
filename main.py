from datetime import datetime
import json
import logging
import time

from project_paths import find_input_pdfs, OUTPUT_FOLDER
from pdf_extraction import extract_pdf
from json_to_excel import convert_to_excel


# Configuration

# INPUT_PDF = "input/River Gardens Accounts 2023.pdf"  # Original PDF name for output folder
# INPUT_PDF = "input/Greenwich creekside 2023 YE.pdf"
# INPUT_PDF = "input/Heart of Greenwich 2022 YE.pdf"
# INPUT_PDF = "input/4118 - 2021-22 Budget (Wren).pdf"
# INPUT_PDF = "input/Gardener House Kidbrooke 2024 YE.pdf"

# INPUT_PDF = "input/Greenwich creekside 2022 YE.pdf"
# INPUT_PDF = "input/Gardener House Kidbrooke 2024 YE.pdf"

# INPUT_PDF = "input2/3631 and 3570 2019-20 Accounts (GP Upper Riverside).pdf"

INPUT_FOLDERS = ["input_mineru_batch_test_pack_gpt"]

PROGRESS_FILE = OUTPUT_FOLDER / "batch_progress.json"
LOG_FOLDER = OUTPUT_FOLDER / "logs"
LOG_FOLDER.mkdir(parents=True, exist_ok=True)

batch_timestamp = datetime.now().strftime("%Y-%m-%d_%H-%M-%S_%f")
LOG_FILE = LOG_FOLDER / f"{batch_timestamp}.log"

TIER = "advanced"
# TIER = "standard"
OCR_MODE = "ocr"


def current_timestamp():
    return datetime.now().astimezone().isoformat(timespec="seconds")

def load_progress():
    """Load existing PDF progress, or return an empty dictionary"""

    if not PROGRESS_FILE.exists():
        return {}

    return json.loads(PROGRESS_FILE.read_text(encoding="utf-8"))

def save_progress(progress):
    """Save current progress, replacing the previous JSON"""
    temporary_file = PROGRESS_FILE.with_suffix(".tmp")

    temporary_file.write_text(
        json.dumps(progress, indent=4),
        encoding="utf-8"
    )

    # Replace the previous progress file with the new version
    temporary_file.replace(PROGRESS_FILE)

def main():
    OUTPUT_FOLDER.mkdir(parents=True, exist_ok=True)

    # Record normal activity, warnings and errors in one log file
    logging.basicConfig(
        filename=LOG_FILE,
        level=logging.INFO,
        format="%(asctime)s - %(levelname)s - %(message)s",
        encoding="utf-8"
    )

    start = time.perf_counter()

    pdf_files = find_input_pdfs(INPUT_FOLDERS)
    total_pdfs_count = len(pdf_files)

    # Load any previously saved processing records
    progress = load_progress() #todo 1.1

    print(f"Found {total_pdfs_count} PDFs")
    logging.info("Batch started | PDFs found: %s", total_pdfs_count)

    if total_pdfs_count == 0:
        logging.warning("No PDFs found in %s", INPUT_FOLDERS)

    for pdf_number, pdf_path in enumerate(pdf_files, start=1):

        # Unique identifier including the input folder
        pdf_id = pdf_path.as_posix()

        print(f"\nProcessing PDF {pdf_number}/{total_pdfs_count}", flush=True)
        logging.info("Started PDF %s/%s: %s", pdf_number, total_pdfs_count, pdf_id)

        # Get or create this PDF's record in the master dictionary
        record = progress.setdefault(pdf_id, {}) #todo 1.2

        # Reset previous attempt's status and timestamps
        started_at = current_timestamp()

        record.update({
            "extraction": "running",
            "extraction_started_at": started_at,
            "extraction_ended_at": None,

            "excel": "pending",
            "excel_started_at": None,
            "excel_ended_at": None,

            "last_updated_at": started_at,
            "last_error": None, #todo ?

            "run_folder": None,
            "excel_path": None
        })

        save_progress(progress)

        current_stage = "extraction"
        try:
            # Stage 1: PDF → MinerU JSON
            run_folder = extract_pdf(input_pdf=pdf_path, tier=TIER, ocr_mode=OCR_MODE)

            record["extraction"] = "completed"
            record["extraction_ended_at"] = current_timestamp()
            record["last_updated_at"] = current_timestamp()
            record["run_folder"] = str(run_folder)
            save_progress(progress)

            logging.info("Extraction completed: %s | %s", pdf_id, run_folder)

            # Stage 2: MinerU JSON → Excel
            current_stage = "excel"

            record["excel"] = "running"
            record["excel_started_at"] = current_timestamp()
            record["last_updated_at"] = current_timestamp()
            save_progress(progress)

            excel_path = convert_to_excel(run_folder)

            record["excel"] = "completed"
            record["excel_ended_at"] = current_timestamp()
            record["last_updated_at"] = current_timestamp()
            record["excel_path"] = str(excel_path)
            save_progress(progress)

            logging.info("Excel completed: %s | %s", pdf_id, excel_path)

            print(
                f"Completed PDF {pdf_number}/{total_pdfs_count}: {pdf_id}\n"
                f"Excel saved to: {excel_path}",
                flush=True
            )

        except Exception as error:
            # Mark which stage returned an error
            record[current_stage] = "failed"
            record[f"{current_stage}_ended_at"] = current_timestamp()
            record["last_updated_at"] = current_timestamp()
            record["last_error"] = f"{type(error).__name__}: {error}" #todo: ?

            # Record the full error traceback in batch.log
            logging.exception(
                "Failed PDF: %s | Stage: %s",
                pdf_id,
                current_stage
            )

            save_progress(progress)

            print(f"FAILED: {pdf_id} | {record['last_error']}", flush=True)

            # Continue with the next PDF
            continue

    logging.info("Batch finished")
    print("\nBatch finished.")

    elapsed_seconds = round(time.perf_counter() - start, 2)
    print(f"TOTAL TIME TAKEN: {elapsed_seconds:.2f} seconds")



if __name__ == "__main__":
    main()