from lxml import etree

# ======================================================
# NAMESPACE
# ======================================================
NS = {"sf": "http://soap.sforce.com/2006/04/metadata"}

# ======================================================
# SORT FUNCTION
# ======================================================
def sort_nodes(root, section, key_field):
    """
    Sorts XML nodes under a given section by the value of key_field.

    Parameters:
        root (lxml.etree._Element): Parsed XML root element
        section (str): Section name in XML
        key_field (str): Field to sort by
    """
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