# python -m pip install beautifulsoup4 openpyxl
# python -m pip install markdown

import json
from pathlib import Path
from markdown import markdown
from project_paths import get_excel_output_path

from bs4 import BeautifulSoup
from openpyxl import Workbook
from openpyxl.utils import get_column_letter
from openpyxl.styles import Alignment, Font


# Configuration
# RUN_FOLDER = "output/Gardener House Kidbrooke 2024 YE/2026-11-18_21-30-45_advanced"
# RUN_FOLDER = "output/River Gardens Accounts 2023/2026-11-18_22-00-38_728771_advanced"
RUN_FOLDER = "output/Lower Riverside Signed Accounts YE 24.03.19/2026-11-19_16-46-03" # "output/Heart of Greenwich 2022 YE/2026-11-18_22-44-56_578367_advanced"


def append_context_below_table(worksheet, context_blocks):
    next_row = worksheet.max_row + 2  # One blank row
    last_column = max(worksheet.max_column, 2) # TODO: make it fixed width?

    # Add a line below the table
    worksheet.merge_cells(
        start_row=next_row,
        start_column=1,
        end_row=next_row,
        end_column=last_column,
    )
    cell = worksheet.cell(row=next_row, column=1)
    cell.value = ("--------------------------------------------------------"
                  "--------------------------------------------------------"
                  "--------------------------------------------------------"
                  "--------------------------------------------------------"
                  "-------------------------------------------------------")
    cell.alignment = Alignment(wrap_text=True, vertical="top")
    next_row += 1

    for block in context_blocks:
        text = block.get("content", "") #todo '

        if not isinstance(text, str) or not text.strip(): #todo '
            continue

        worksheet.merge_cells(
            start_row=next_row,
            start_column=1,
            end_row=next_row,
            end_column=last_column,
        )
        cell = worksheet.cell(row=next_row, column=1)
        cell.value = text
        cell.alignment = Alignment(wrap_text=True, vertical="top")
        next_row += 1


def write_table_to_excel(table_content, worksheet):
    # MinerU may output tables as HTML or Markdown
    soup = BeautifulSoup(table_content, "html.parser")
    html_table = soup.find("table")

    # If not HTML, convert Markdown table syntax into HTML
    if html_table is None:
        converted_html = markdown(table_content, extensions=["tables"])
        soup = BeautifulSoup(converted_html, "html.parser")
        html_table = soup.find("table")

    # Do not create an empty Excel
    if html_table is None:
        raise ValueError("Could not parse table as HTML or Markdown")

    # Excel coordinates already taken by HTML cells, including merged areas
    occupied_cells = set()

    for row_num, html_row in enumerate(html_table.find_all("tr"), start=1):
        col_num = 1

        row_cells = html_row.find_all(["td", "th"], recursive=False) ##TODO: test

        # Identify a row containing only one merged, non-empty cell
        # Check if exactly one cell in the row, that cell spans multiple columns, and that cell contains text.
        is_subheading = (
                len(row_cells) == 1
                and int(row_cells[0].get("colspan", 1)) > 1
                and bool(row_cells[0].get_text(" ", strip=True)) #TODO
        )

        # Only direct cells of this row (not cells inside nested tables)
        for html_cell in html_row.find_all(["td", "th"], recursive=False):

            # Move past columns occupied by a previous merged cell
            while (row_num, col_num) in occupied_cells:
                col_num += 1

            cell_text = html_cell.get_text(" ", strip=True)

            # HTML attributes specify how many rows/columns a cell spans
            row_span = int(html_cell.get("rowspan", 1))
            col_span = int(html_cell.get("colspan", 1))

            # Write the original extracted content as text
            excel_cell = worksheet.cell(row=row_num, column=col_num)
            excel_cell.value = cell_text
            excel_cell.data_type = "s"

            if is_subheading:
                excel_cell.font = Font(bold=True)

            # Reserve all positions covered by this cell
            for occupied_row in range(row_num, row_num + row_span):
                for occupied_col in range(col_num, col_num + col_span):
                    occupied_cells.add((occupied_row, occupied_col))

            # Recreate the HTML cell merge in Excel
            if row_span > 1 or col_span > 1:
                worksheet.merge_cells(
                    start_row=row_num,
                    start_column=col_num,
                    end_row=row_num + row_span - 1,
                    end_column=col_num + col_span - 1,
                )

            # Move to the column immediately after this cell
            col_num += col_span

    # Basic column widths for readability
    worksheet.column_dimensions["A"].width = 55

    for col_num in range(2, worksheet.max_column + 1):
        column_letter = get_column_letter(col_num)
        worksheet.column_dimensions[column_letter].width = 18

def convert_to_excel(run_folder=RUN_FOLDER):
    project_folder = Path(__file__).resolve().parent
    run_folder_path = Path(run_folder)

    # If using hardcoded relative path, convert to absolute path
    if not run_folder_path.is_absolute():
        run_folder_path = project_folder / run_folder_path


    # Identify the PDF and extraction run from their folder names
    pdf_name = run_folder_path.parent.name
    json_timestamp = run_folder_path.name
    json_timestamp = json_timestamp.replace("_advanced", "") # Can be removed, only needed as some earlier runs appended it to folder name.


    # Read the JSON from its original extraction folder
    input_path = run_folder_path / "structured_content.json"

    # # Save finished Excel files in output/excel
    # excel_folder = project_folder / "output" / "excel"
    # excel_folder.mkdir(parents=True, exist_ok=True)

    excel_filename = f"{pdf_name}_{json_timestamp}.xlsx"
    # output_path = excel_folder / excel_filename # OLD

    # TODO: test
    output_path = get_excel_output_path(run_folder_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)

    # Also save finished Excel files original extraction folder
    run_excel_path = run_folder_path / excel_filename

    # Load MinerU's structured JSON into Python dictionaries/lists
    document = json.loads(input_path.read_text(encoding="utf-8"))

    workbook = Workbook()
    total_tables = 0

    # TODO: convert all numbers from string. Subtotal check

    # MinerU organises content by page, then by content block
    for page in document["pages"]:
        page_number = page["page_idx"] + 1
        tables_on_page = 0

        context_blocks = [] # All text before the table and after the last one, but only from the same page as the current table
        for block in page["blocks"]:

            # Only export table blocks, ignore other text, headings, etc.
            if block.get("type") != "table":
                context_blocks.append(block)
                continue

            tables_on_page += 1
            total_tables += 1

            # Reuse the default worksheet for the first table
            if total_tables == 1:
                worksheet = workbook.active
            else:
                worksheet = workbook.create_sheet()

            # Example worksheet name: P03_T02 = page 3, table 2
            worksheet.title = f"P{page_number:02d}_T{tables_on_page:02d}"

            # Each table block contains its HTML as a string
            table_html = block["content"]

            write_table_to_excel(table_html, worksheet)

            # Append preceding content from that page, below the table:
            append_context_below_table(worksheet, context_blocks)
            context_blocks = []



    if total_tables == 0:
        raise ValueError("No tables found")


    workbook.save(output_path)
    workbook.save(run_excel_path)

    print(f"Exported {total_tables} tables")
    print(f"Saved to: {output_path}")
    print(f"Saved to: {run_excel_path}")


    # TODO: test
    excel_config = {
        "source_run_folder": str(run_folder_path),
        "source_json": input_path.name,
        "excel_filename": output_path.name,
        "tables_exported": total_tables,
        "include_context": True,
        "version": "1.2",
        "status": "completed",
    }

    config_path = output_path.parent / f"{output_path.stem}_excel_config.json"

    config_path.write_text(
        json.dumps(excel_config, indent=4),
        encoding="utf-8"
    )



    return output_path


if __name__ == "__main__":
    convert_to_excel()
