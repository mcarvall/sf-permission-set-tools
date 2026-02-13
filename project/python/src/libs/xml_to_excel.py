import os
import json
import warnings
from lxml import etree
from openpyxl import Workbook
from .xml_sort import sort_nodes

warnings.simplefilter("ignore", UserWarning)
# ======================================================
# CONFIG FILE
# ======================================================
CONFIG_FILE = os.path.join(os.path.dirname(__file__), "../config/permissionset_types.json")

# ======================================================
# LOAD CONFIG
# ======================================================
try:
    with open(CONFIG_FILE, "r", encoding="utf-8") as f:
        CONFIG = json.load(f)
except FileNotFoundError:
    raise FileNotFoundError(f"Config file not found: {CONFIG_FILE}")
except json.JSONDecodeError as e:
    raise ValueError(f"Error parsing JSON config: {CONFIG_FILE}\n{e}")

# ======================================================
# CONFIG VALIDATION
# ======================================================
def validate_config(cfg):
    for section, data in cfg.items():

        if not isinstance(data, dict):
            raise ValueError(f"Section '{section}' must be a dictionary/object")

        # SIMPLE SECTION
        if data.get("simple"):
            continue

        if "key" not in data:
            raise ValueError(f"Missing 'key' in section '{section}'")

        if "values" not in data or not isinstance(data["values"], list):
            raise ValueError(f"'values' must be a list in section '{section}'")

# Validate the JSON config
validate_config(CONFIG)

# ======================================================
# NAMESPACE
# ======================================================
NS = {"sf": "http://soap.sforce.com/2006/04/metadata"}

# ======================================================
# EXCEL GENERATION FROM XML
# ======================================================
def generate_excel_from_xml(input_xml_path, output_excel_path=None):
    """
    Convert Permission Set XML into Excel using CONFIG_FILE sections,
    automatically sorting nodes.

    Parameters:
        input_xml_path (str): Path to the XML input file
        output_excel_path (str): Path to save the Excel file. If None, uses same folder as input
    """
     # Load XML
    parser = etree.XMLParser(remove_blank_text=False)
    tree = etree.parse(input_xml_path, parser)
    root = tree.getroot()

    sections_config = CONFIG

    # ======================================================
    # SORT NODES (para todas as complexas)
    # ======================================================
    for section, cfg in sections_config.items():
        if cfg.get("simple"):
            continue
        sort_nodes(root, section, cfg["key"])

    # ======================================================
    # EXCEL
    # ======================================================
    wb = Workbook()
    wb.remove(wb.active)

    # 1️⃣ Planilha única para sections simples
    simple_ws = wb.create_sheet(title="General")
    simple_ws.append(["Section", "Value"])  # Cabeçalho

    # 2️⃣ Planilhas separadas para sections complexas
    for section, cfg in sections_config.items():
        if cfg.get("simple"):
            # Adiciona todas as sections simples nesta planilha
            nodes = root.findall(f"sf:{section}", NS)
            for n in nodes:
                value = n.text if n.text else ""
                simple_ws.append([section, value])
            continue

        # Complex sections → planilhas separadas
        ws = wb.create_sheet(title=section)
        key_field = cfg["key"]
        value_fields = cfg["values"]
        ws.append([key_field] + value_fields)

        nodes = root.findall(f"sf:{section}", NS)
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

    # Auto-size para planilha de simples
    for col in simple_ws.columns:
        max_len = max(len(str(cell.value or "")) for cell in col)
        simple_ws.column_dimensions[col[0].column_letter].width = max_len + 2

    # ======================================================
    # Determine output path
    # ======================================================
    base_name = os.path.basename(input_xml_path).replace(".permissionset-meta", "").replace(".xml", ".xlsx")
    if output_excel_path is None:
        folder = os.path.dirname(input_xml_path)
    else:
        folder = output_excel_path

    output_excel_path = os.path.join(folder, base_name)

    wb.save(output_excel_path)
    print(f"Excel saved at: {output_excel_path}")