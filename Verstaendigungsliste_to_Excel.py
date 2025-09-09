import fitz  # PyMuPDF
import re
import openpyxl
import tkinter as tk
from tkinter import filedialog

def extract_and_format_data(pdf_path, output_file):
    # Open the PDF file
    pdf_document = fitz.open(pdf_path)

    extracted_data = []
    valid_start_patterns = re.compile(r"^(IFAT|K00|00)")
    footer_patterns = [
        "Infineon Technologies Austria, Siemensstraße 2,  9500 Villach",
        "phone: +43(0) 5 1777 2594",
        "email:  kalibrierung.vih@infineon.com",
        re.compile(r"Page \d+ of \d+"),
        "Ihre gesperrten Geräte:"
    ]

    def is_footer_line(line):
        for pattern in footer_patterns:
            if isinstance(pattern, str) and pattern in line:
                return True
            elif isinstance(pattern, re.Pattern) and pattern.search(line):
                return True
        return False

    mark_gesperrtes_geraet = False

    for page_num in range(len(pdf_document)):
        page = pdf_document.load_page(page_num)
        text = page.get_text("text")

        # Split text into lines and process each line
        lines = text.split("\n")
        buffer = []

        for line in lines:
            line = line.strip()
            if is_footer_line(line):
                continue

            if "!" in line:
                mark_gesperrtes_geraet = True  # Start marking from this point

            if valid_start_patterns.match(line):
                if buffer:
                    # Process the buffered data
                    combined_line = "; ".join(buffer)
                    if mark_gesperrtes_geraet:
                        combined_line += "; Gesperrtes Gerät"
                    extracted_data.append(combined_line)
                    buffer = []
                buffer.append(line)
            else:
                if buffer:
                    buffer.append(line)

        if buffer:
            # Process any remaining buffered data
            combined_line = "; ".join(buffer)
            if mark_gesperrtes_geraet:
                combined_line += "; Gesperrtes Gerät"
            extracted_data.append(combined_line)

    # Create an Excel workbook and worksheet
    workbook = openpyxl.Workbook()
    sheet = workbook.active
    sheet.title = "Data"

    # Write headers
    headers = ["Inventory", "Serialnumber", "Owner", "Device", "Date", "Calibration"]
    sheet.append(headers)

    # Write data
    for line in extracted_data:
        parts = line.split("; ")
        sheet.append(parts)

    # Save the Excel file
    workbook.save(output_file)

def select_pdf_file():
    root = tk.Tk()
    root.withdraw()  # Hide the root window
    pdf_path = filedialog.askopenfilename(
        title="Select PDF file",
        filetypes=[("PDF files", "*.pdf"), ("All files", "*.*")]
    )
    return pdf_path

if __name__ == "__main__":
    # Path to the input PDF file
    pdf_path = select_pdf_file()
    if pdf_path:
        # Path to the output Excel file
        output_file = "formatted_output.xlsx"
        extract_and_format_data(pdf_path, output_file)
    else:
        print("No file selected.")
