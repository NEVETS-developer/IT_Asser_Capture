
import platform
import psutil
import socket
import getpass
import subprocess
import openpyxl
import os

from datetime import datetime

FILE_NAME = "IT_Asset_Register.xlsx"

HEADERS = [
    "Computer Name",
    "Assigned User",
    "Department",
    "Location",
    "Manufacturer",
    "Model",
    "Serial Number",
    "Processor",
    "RAM (GB)",
    "Storage (GB)",
    "IP Address",
    "Windows Version",
    "Date Captured"
]


def powershell(command):

    result = subprocess.run(
        ["powershell", "-NoProfile", "-Command", command],
        capture_output=True,
        text=True
    )

    return result.stdout.strip()


def capture_asset():

    print("\n===== ASSET CLASSIFICATION =====")

    department = input("Enter department: ")
    location = input("Enter location/station: ")

    computer_name = socket.gethostname()

    username = getpass.getuser()

    manufacturer = powershell(
        "(Get-CimInstance Win32_ComputerSystem).Manufacturer"
    )

    model = powershell(
        "(Get-CimInstance Win32_ComputerSystem).Model"
    )

    serial = powershell(
        "(Get-CimInstance Win32_BIOS).SerialNumber"
    )

    processor = platform.processor()

    ram = round(
        psutil.virtual_memory().total / (1024 ** 3), 2
    )

    storage = round(
        psutil.disk_usage("C:\\").total / (1024 ** 3), 2
    )

    ip_address = socket.gethostbyname(computer_name)

    windows_version = platform.platform()

    capture_date = datetime.now().strftime(
        "%d-%m-%Y %H:%M:%S"
    )

    return [
        computer_name,
        username,
        department,
        location,
        manufacturer,
        model,
        serial,
        processor,
        ram,
        storage,
        ip_address,
        windows_version,
        capture_date
    ]


def save_to_excel(asset):

    folder = os.path.dirname(os.path.abspath(__file__))
    file_path = os.path.join(folder, FILE_NAME)

    if os.path.exists(file_path):
        workbook = openpyxl.load_workbook(file_path)
    else:
        workbook = openpyxl.Workbook()

    # Use a separate sheet to preserve your earlier register
    sheet_name = "Automated Capture"

    if sheet_name in workbook.sheetnames:
        sheet = workbook[sheet_name]
    else:
        sheet = workbook.create_sheet(sheet_name)

    if sheet.max_row == 1 and sheet["A1"].value is None:
        sheet.append(HEADERS)

    elif [cell.value for cell in sheet[1]] != HEADERS:
        print("The automated capture sheet has incompatible headers.")
        print("Please check the workbook before continuing.")
        workbook.close()
        return

    serial = str(asset[6]).strip()

    # Ignore generic or unavailable serial numbers
    invalid_serials = [
        "", "none", "unknown", "not available",
        "to be filled by o.e.m.", "default string"
    ]

    valid_serial = serial.lower() not in invalid_serials

    for row in sheet.iter_rows(min_row=2, values_only=True):

        existing_serial = str(row[6] or "").strip()

        if valid_serial and existing_serial.lower() == serial.lower():
            print("\nDUPLICATE ASSET DETECTED!")
            print("Serial Number:", serial)
            print("This computer is already registered.")
            workbook.close()
            return

        if not valid_serial and row[0] == asset[0]:
            print("\nDUPLICATE COMPUTER DETECTED!")
            print("Computer Name:", asset[0])
            workbook.close()
            return

    sheet.append(asset)

    workbook.save(file_path)
    workbook.close()

    print("\nAsset successfully registered!")
    print("Saved to:", file_path)


asset = capture_asset()

print("\n===== CAPTURED ASSET =====")

for heading, value in zip(HEADERS, asset):
    print(f"{heading}: {value}")

save_to_excel(asset)
