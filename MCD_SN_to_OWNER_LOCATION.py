import requests
from requests_ntlm import HttpNtlmAuth
import pandas as pd
import tkinter as tk
from tkinter import simpledialog, filedialog
import os

# Create a Tkinter root window (required for dialogs)
root = tk.Tk()
root.withdraw()  # Hides the main window

# Prompt the user for credentials using dialogs
def get_credential(prompt, is_password=False):
    if is_password:
        cred = simpledialog.askstring("Credential Required", prompt, show='*')
    else:
        cred = simpledialog.askstring("Credential Required", prompt)
    return cred

username = get_credential("Enter your MCDtools username:")
if not username:
    print("Username not provided. Exiting.")
    exit()

password = get_credential("Enter your MCDtools password:", is_password=True)
if not password:
    print("Password not provided. Exiting.")
    exit()

# Prompt the user to select the Excel file
def get_excel_file():
    file_path = filedialog.askopenfilename(title="Select Excel File", filetypes=[("Excel Files", "*.xlsx *.xls")])
    if not file_path:
        print("No file selected. Exiting.")
        exit()
    return file_path

excel_file = get_excel_file()

# Display a note about the required structure of the Excel file
note = """
Note: The selected Excel file should have the following structure (NO HEADER):

| LCRY0354N10504 |
| 100141         |
| 2479           |

Please ensure that the Excel file has NO HEADER and the serial numbers are in the first column (Column A).
"""
print(note)

# Read serial numbers from the selected Excel file (no header)
try:
    # Read without header and convert first column to string
    df = pd.read_excel(excel_file, header=None, dtype={0: str})
    # Rename the first column to 'SerialNumber' for easier reference
    df.columns = ['SerialNumber'] + [f'Column_{i}' for i in range(1, len(df.columns))]
    # Remove any NaN values from the SerialNumber column
    df = df.dropna(subset=['SerialNumber'])
except FileNotFoundError:
    print("The selected Excel file was not found. Please ensure it is in the same directory as the script.")
    exit()
except Exception as e:
    print(f"Error reading Excel file: {e}")
    exit()

# Define the base URL (without the serial number)
base_url = 'https://webnetprod.muc.infineon.com/MCDToolsAPI/api/Items/SerialNumber/'

# Define the output Excel file name in the same directory as input file
input_directory = os.path.dirname(excel_file)
input_filename = os.path.basename(excel_file)
input_name_without_ext = os.path.splitext(input_filename)[0]
output_file = os.path.join(input_directory, f'{input_name_without_ext}_output.xlsx')

print(f"Input file: {excel_file}")
print(f"Output file will be saved as: {output_file}")

# List to store the results
results = []

# Iterate over each serial number in the Excel file
for serial_number in df['SerialNumber']:
    print(f"Processing serial number: {serial_number}")
    try:
        response = requests.get(
            f'{base_url}{serial_number}',
            auth=HttpNtlmAuth(username, password),
            verify=False
        )
    except requests.exceptions.RequestException as e:
        print(f"Request error for serial number {serial_number}: {e}")
        results.append({
            'InventoryNumber': 'ERROR',
            'SerialNumber': serial_number,
            'Owner': 'ERROR',
            'Email': 'ERROR',
            'Location': 'ERROR'
        })
        continue

    if response.status_code == 200:
        data = response.json()
        if not data:
            print(f"No data found for Serial Number {serial_number}")
            results.append({
                'InventoryNumber': 'NULL',
                'SerialNumber': serial_number,
                'Owner': 'NULL',
                'Email': 'NULL',
                'Location': 'NULL'
            })
            continue

        # Extract the relevant fields
        try:
            inventory_number = f"IFAT {data[0].get('InventoryNumber', 'NULL')}"
            location = data[0].get('Location', 'NULL')
            owner = data[0].get('Owner', {})
            first_name = owner.get('FirstName', '')
            last_name = owner.get('LastName', '')
            full_name = f"{first_name} {last_name}".strip() if first_name or last_name else 'NULL'
            email = owner.get('EmailAddress', 'NULL')
        except Exception as e:
            print(f"Error extracting fields for Serial Number {serial_number}: {e}")
            results.append({
                'InventoryNumber': 'ERROR',
                'SerialNumber': serial_number,
                'Owner': 'ERROR',
                'Email': 'ERROR',
                'Location': 'ERROR'
            })
            continue

        results.append({
            'InventoryNumber': inventory_number,
            'SerialNumber': serial_number,
            'Owner': full_name,
            'Email': email,
            'Location': location
        })

    else:
        print(f"API request failed for Serial Number {serial_number}. Status code: {response.status_code}")
        results.append({
            'InventoryNumber': 'ERROR',
            'SerialNumber': serial_number,
            'Owner': 'ERROR',
            'Email': 'ERROR',
            'Location': 'ERROR'
        })

# Create a DataFrame from the results and write to Excel
try:
    df_output = pd.DataFrame(results)
    df_output.to_excel(output_file, index=False)
    print(f"Data has been successfully written to {output_file}")
except Exception as e:
    print(f"Error writing to Excel file: {e}")
