# MCD_SN_to_OWNER_LOCATION

## Description
Python script that queries Infineon's MCDTools API to retrieve device information (inventory number, owner, email, location) for multiple serial numbers from an Excel file.

## Prerequisites
- Python 3.6+
- Windows OS (NTLM authentication required)
- Infineon network access
- Valid MCDtools credentials

## Installation
pip install requests requests-ntlm pandas openpyxl

Input File Requirements

Format: Excel (.xlsx/.xls)
Structure: NO header row
Data: Serial numbers in Column A only

# Example:
LCRY0354N10504
100141
2479

# Usage:
Run: python mcdtools_lookup.py
Enter MCDtools credentials when prompted
Select your Excel file
Script processes all serial numbers
Output saved as [input_filename]_output.xlsx in same directory

# Output:
Excel file with columns:
InventoryNumber: Device inventory (IFAT prefix)
SerialNumber: Original serial number
Owner: Device owner name
Email: Owner's email
Location: Device location

# Status Values:
NULL: No data found
ERROR: Request/processing failed

# Troubleshooting:
Ensure input file has no headers
Verify MCDtools credentials
Check network connectivity
Close output file if already open

# Security:
Credentials not stored
Internal Infineon use only
SSL verification disabled for internal API

# Verstaendigungsliste_to_Excel

## Description
Python script that extracts structured data from PDF calibration reports and converts it to Excel format. Specifically designed to process monthly  calibration documens.
If the PDF format changes, this script could need a revision.

## Prerequisites
- Python 3.6+
- PyMuPDF library
- openpyxl library
- tkinter (usually included with Python)

## Installation
pip install PyMuPDF openpyxl

# Features

PDF Text Extraction: Extracts text content from multi-page PDF files
Pattern Recognition: Identifies valid inventory numbers (IFAT, K00, 00 prefixes)
Footer Filtering: Removes standard footer content and page numbers
Blocked Device Detection: Marks devices as "Gesperrtes Gerät" when "!" symbol detected
Excel Export: Generates structured Excel output with predefined headers

# Input Requirements:
Format: PDF files (.pdf)
Content: Calibration reports with structured device data
Expected Patterns: Lines starting with IFAT, K00, or 00

# Usage:
Run: python pdf_extractor.py
Select PDF file using file dialog
Script processes all pages automatically
Output saved as formatted_output.xlsx in script directory

# Output Structure:
Excel file with columns:
Inventory: Device inventory number
Serialnumber: Device serial number
Owner: Device owner information
Device: Device type/description
Date: Calibration date
Calibration: Calibration status/notes


# Exe

Both programs can be run as .exe which includes everything for the scripts. (Imports, python dependencies)
See the folder executables