from lxml import etree
from openpyxl import Workbook
import os
import json
import subprocess

# ======================================================
# CONFIGURATION
# ======================================================
PROJECT_PATH = r"D:/Projects/Salesforce/Altice_Labs/acct-sf-metadata"
BRANCHES = ["promotions/uat", "promotions/sit"]

# Agora é uma lista relativa ao PROJECT_PATH
INPUT_FILES = [
    "force-app/main/default/permissionsets/ALT_PS_PT_GESTO_DE_CATLOGO.permissionset-meta.xml",
    "force-app/main/default/permissionsets/ALT_PS_PT_OPERAES_AGENTE_FO.permissionset-meta.xml"
]

CONFIG_FILE = "./permissionset_config.json"

# ======================================================
# NAMESPACE
# ======================================================
NS = {"sf": "http://soap.sforce.com/2006/04/metadata"}

# ======================================================
# LOAD CONFIG
# ======================================================
with open(CONFIG_FILE, "r", encoding="utf-8") as f:
    CONFIG = json.load(f)

# Configuração global de gerar XML ordenado
GENERATE_SORTED_XML = CONFIG.get("generate_sorted_xml", True)
GENERATE_EXCEL = CONFIG.get("generate_excel", True)

GLOBAL_CONFIG_KEYS = {
    "generate_sorted_xml",
    "generate_excel"
}

# ======================================================
# CONFIG VALIDATION
# ======================================================
def validate_config(cfg):
    for section, data in cfg.items():

        # Skip global config
        if section in GLOBAL_CONFIG_KEYS:
            continue

        if not isinstance(data, dict):
            raise ValueError(f"Section '{section}' must be an object")

        # SIMPLE SECTION
        if data.get("simple"):
            continue

        if "key" not in data:
            raise ValueError(f"Missing 'key' in section '{section}'")

        if "values" not in data or not isinstance(data["values"], list):
            raise ValueError(f"'values' must be a list in section '{section}'")



validate_config(CONFIG)

# ======================================================
# SORT FUNCTION
# ======================================================
def sort_nodes(root, section, key_field):
    nodes = root.findall(f"sf:{section}", NS)
    if not nodes:
        return

    mapped = []
    for n in nodes:
        key_node = n.find(f"sf:{key_field}", NS)
        if key_node is not None and key_node.text:
            mapped.append((key_node.text, n))

    if not mapped:
        return

    mapped.sort(key=lambda x: x[0])

    for n in nodes:
        root.remove(n)

    for _, n in mapped:
        root.append(n)


# ======================================================
# EXCEL GENERATION
# ======================================================
def generate_permissions_excel(root, sections_config, excel_path, generate_excel):

    if not generate_excel:
        print("Skipping Excel generation (generate_excel=False).")
        return

    wb = Workbook()
    wb.remove(wb.active)

    for section, cfg in sections_config.items():

        # Skip global configuration keys
        if section in GLOBAL_CONFIG_KEYS:
            continue

        ws = wb.create_sheet(title=section)

        # =========================================
        # SIMPLE NODE
        # =========================================
        if cfg.get("simple"):
            ws.append(["value"])

            nodes = root.findall(f"sf:{section}", NS)

            for n in nodes:
                ws.append([n.text if n.text else ""])

            continue

        # =========================================
        # COMPLEX NODE
        # =========================================
        key_field = cfg["key"]
        value_fields = cfg["values"]

        # Header com a nova coluna 'row'
        # ws.append(["row", key_field] + value_fields)

        # Header (sem a coluna 'row')
        ws.append([key_field] + value_fields)

        nodes = root.findall(f"sf:{section}", NS)
        # for idx, n in enumerate(nodes, start=1):
            # row = [idx]  # primeira coluna = número da linha
        for n in nodes:
            row = []

            key_node = n.find(f"sf:{key_field}", NS)
            row.append(key_node.text if key_node is not None else "")

            for field in value_fields:
                val_node = n.find(f"sf:{field}", NS)
                row.append(val_node.text if val_node is not None else "")

            ws.append(row)

        # Auto-size columns
        for col in ws.columns:
            max_len = max(len(str(cell.value or "")) for cell in col)
            ws.column_dimensions[col[0].column_letter].width = max_len + 2

    wb.save(excel_path)

# ======================================================
# GIT CHECKOUT
# ======================================================
def checkout_branch(branch_name):
    print(f"Resetting local changes...")
    subprocess.run(
        ["git", "reset", "--hard"],
        cwd=PROJECT_PATH,
        check=True
    )

    subprocess.run(
        ["git", "clean", "-fd"],
        cwd=PROJECT_PATH,
        check=True
    )

    print(f"Checking out branch {branch_name}...")
    subprocess.run(
        ["git", "checkout", branch_name],
        cwd=PROJECT_PATH,
        check=True
    )

    print(f"Pulling latest changes for {branch_name}...")
    subprocess.run(
        ["git", "pull"],
        cwd=PROJECT_PATH,
        check=True
    )


# ======================================================
# MAIN EXECUTION
# ======================================================
for branch in BRANCHES:
    checkout_branch(branch)

    for relative_file in INPUT_FILES:
        input_file = os.path.join(PROJECT_PATH, relative_file)
        ps_name = os.path.basename(input_file).replace(".permissionset-meta.xml", "")

        branch_safe = branch.split("/")[-1].upper()

        # Saída organizada por branch e permission set
        output_dir = os.path.join("output", branch_safe)
        os.makedirs(output_dir, exist_ok=True)

        output_excel = os.path.join(output_dir, f"{branch_safe}_{ps_name}.xlsx")
        output_xml = os.path.join(output_dir, f"{branch_safe}_{ps_name}.permissionset-meta.xml")

        # ======================================================
        # LOAD XML
        # ======================================================
        parser = etree.XMLParser(remove_blank_text=False)
        tree = etree.parse(input_file, parser)
        root = tree.getroot()

        # ======================================================
        # SORT XML (GLOBAL CONFIG)
        # ======================================================
        if GENERATE_SORTED_XML:
            for section, cfg in CONFIG.items():
                if section in GLOBAL_CONFIG_KEYS:
                    continue
                if cfg.get("simple"):
                    continue
                sort_nodes(root, section, cfg["key"])

        # ======================================================
        # GENERATE EXCEL (GLOBAL CONFIG)
        # ======================================================
        generate_permissions_excel(
            root,
            CONFIG,
            output_excel,
            GENERATE_EXCEL
        )

        # ======================================================
        # SAVE SORTED XML (ONLY IF ENABLED)
        # ======================================================
        if GENERATE_SORTED_XML:
            tree.write(
                output_xml,
                pretty_print=True,
                xml_declaration=True,
                encoding="UTF-8"
            )
            print(f" - XML:   {output_xml}")
        else:
            print(" - XML generation skipped (generate_sorted_xml=False)")


        print(f"Permission Set processed successfully:")
        print(f" - XML:   {output_xml}")
        print(f" - Excel:{output_excel}")
