import platform
import psutil
import socket
import subprocess

def get_computer_details():

    computer_name = socket.gethostname()

    processor = platform.processor()

    operating_system = platform.system()

    windows_version = platform.version()

    ram = round(
        psutil.virtual_memory().total / (1024 ** 3), 2
    )

    disk = psutil.disk_usage("C:\\")
    storage = round(disk.total / (1024 ** 3), 2)

    print("===== COMPUTER HARDWARE REPORT =====")
    print("Computer Name:", computer_name)
    print("Processor:", processor)
    print("Operating System:", operating_system)
    print("Windows Version:", windows_version)
    print("Installed RAM:", ram, "GB")
    print("Total Storage:", storage, "GB")


get_computer_details()
