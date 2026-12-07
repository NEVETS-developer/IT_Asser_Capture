import platform
import psutil
import socket
import getpass
import subprocess
import openpyxl
import os
from datetime import datetime

FILE_NAME = "IT_Asset_Register.xlsx"


def powershell(command):

    result = subprocess.run(
        ["powershell", "-NoProfile", "-Command", command],
        capture_output=True,
        text=True
    )

    return result.stdout.strip()


def capture_asset():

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

    if os.path.exists(FILE_NAME):

        workbook = openpyxl.load_workbook(FILE_NAME)
        sheet = workbook.active

    else:

        workbook = openpyxl.Workbook()
        sheet = workbook.active

        sheet.append([
            "Computer Name",
            "Assigned User",
            "Manufacturer",
            "Model",
            "Serial Number",
            "Processor",
            "RAM (GB)",
            "Storage (GB)",
            "IP Address",
            "Windows Version",
            "Date Captured"
        ])

    sheet.append(asset)

    workbook.save(FILE_NAME)

    print("\nAsset successfully saved to Excel!")


asset = capture_asset()

print("\n===== IT ASSET DETAILS =====")

for item in asset:
    print(item)

save_to_excel(asset)
