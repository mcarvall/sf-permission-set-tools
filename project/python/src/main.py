import os
from libs.xml_to_excel import generate_excel_from_xml
from libs.excel_to_xml import generate_xml_from_excel

# =========================
# Caminhos padrão para debug
# =========================
DEFAULT_INPUT_XML = r"D:\Projects\Salesforce\Altice_Labs\acct-sf-metadata\force-app\main\default\permissionsets\ALT_Base_Runtime_ReadOnly.permissionset-meta.xml"
DEFAULT_OUTPUT_FOLDER = r"C:\Users\miche\Downloads"
DEFAULT_INPUT_XLSX = r"C:\Users\miche\Downloads\ALT_Base_Runtime_ReadOnly.xlsx"


def get_file_path(expected_extension, default_path=None):
    if default_path:
        print(f"Press Enter to use default path: {default_path}")
    path = input("Enter file path: ").strip('"')
    if not path and default_path:
        path = default_path

    if not os.path.exists(path):
        print("File not found.")
        return None

    if not path.lower().endswith(expected_extension):
        print(f"Invalid file type. Expected {expected_extension}")
        return None

    return path


def menu():
    print("\nChoose a function:")
    print("1 - Generate Excel file from Permission Set XML file")
    print("2 - Generate XML Permission Set File from XLSX Excel")
    return input("Option: ")


def main():
    while True:
        choice = menu()

        # OPTION 1: XML → Excel
        if choice == "1":
            path = get_file_path(".xml", default_path=DEFAULT_INPUT_XML)
            if path:
                output_path = input(f"Enter desired output Excel path (or press Enter to use default folder: {DEFAULT_OUTPUT_FOLDER}): ").strip('"')
                if not output_path:
                    output_path = DEFAULT_OUTPUT_FOLDER
                generate_excel_from_xml(path, output_path)

        # OPTION 2: Excel → XML
        elif choice == "2":
            path = get_file_path(".xlsx", default_path=DEFAULT_INPUT_XLSX)
            if path:
                generate_xml_from_excel(path)

        else:
            print("Invalid option.")

        again = input("\nRun another operation? (y/n): ").lower()
        if again != "y":
            break


if __name__ == "__main__":
    main()