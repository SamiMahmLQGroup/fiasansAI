import os
import time

from pypdf import PdfReader
from json_to_excel import convert_to_excel
from project_paths import PROJECT_FOLDER, get_extraction_folder

os.environ["MINERU_TELEMETRY_DISABLED"] = "1"

import json
from pathlib import Path
from datetime import datetime
from time import perf_counter

from mineru.parser import parse # parse() performs document analysis and extraction.
from mineru.parser.writer import FileBasedDataWriter

# Configuration

# INPUT_PDF = "input/River Gardens Accounts 2023.pdf"  # Original PDF name for output folder
# INPUT_PDF = "input/Greenwich creekside 2023 YE.pdf"
# INPUT_PDF = "input/Heart of Greenwich 2022 YE.pdf"
# INPUT_PDF = "input/4118 - 2021-22 Budget (Wren).pdf"
# INPUT_PDF = "input/Gardener House Kidbrooke 2024 YE.pdf"

# INPUT_PDF = "input/Greenwich creekside 2022 YE.pdf"
# INPUT_PDF = "input/Gardener House Kidbrooke 2024 YE.pdf"

# TODO: The remaining ~2 PDFs that haven't been used. Also the second set emailed.
INPUT_PDF = "qwerty" # "input2/3631 and 3570 2019-20 Accounts (GP Upper Riverside).pdf"

TIER = "advanced"
# TIER = "standard"
OCR_MODE = "ocr"


# Convert PDF into JSON
def extract_pdf(input_pdf=INPUT_PDF, tier=TIER, ocr_mode=OCR_MODE):
    start_time = time.time()
    # folder = Path(__file__).resolve().parent
    # pdf_path = folder / input_pdf

    # TODO: test
    folder = PROJECT_FOLDER
    pdf_path = folder / input_pdf


    if not pdf_path.is_file():
        raise FileNotFoundError(pdf_path)

    timestamp = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")

    # output_dir = (
    #         folder
    #         / "output"
    #         / pdf_path.stem
    #         / f"{timestamp}"
    # )
    #
    # output_dir.mkdir(parents=True, exist_ok=True)

    # TODO: test
    output_dir = get_extraction_folder(input_pdf, timestamp)
    output_dir.mkdir(parents=True, exist_ok=True)

    print(f"Processing {pdf_path.name}", flush=True)

    start = perf_counter()

    result = parse(str(pdf_path), tier=tier, ocr_mode=ocr_mode)
    result.save(FileBasedDataWriter(str(output_dir)))

    elapsed_seconds = round(perf_counter() - start, 2)
    print(f"Completed in {elapsed_seconds:.1f} seconds")
    print(f"Saved to: {output_dir}")
    print("Time taken {}".format(time.time() - start_time))

    # Count pages in the original PDF
    pdf_page_count = len(PdfReader(str(pdf_path)).pages)

    structured_json_path = output_dir / "structured_content.json"
    data = json.loads(structured_json_path.read_text(encoding="utf-8"))

    # Count pages and table blocks in MinerU's output
    processed_page_count = len(data["pages"])

    table_count = sum(
        block.get("type") == "table"
        for page in data["pages"]
        for block in page["blocks"]
    )

    run_config = {
        "input_pdf": str(input_pdf),
        "tier": tier,
        "ocr_mode": ocr_mode,
        "timestamp": timestamp,
        "processing_seconds": elapsed_seconds,
        "pdf_page_count": pdf_page_count,
        "processed_page_count": processed_page_count,
        "table_count": table_count,
        "version": "1",
        "status": "completed"
    }

    config_path = output_dir / "run_config.json"
    config_path.write_text(
        json.dumps(run_config, indent=4),
        encoding="utf-8"
    )

    return output_dir


if __name__ == "__main__":
    extract_pdf()
