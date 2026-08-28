import re
import sys
import xml.etree.ElementTree as ET
import zipfile

SOURCE = r"C:\Users\SALES\Downloads\inventory-export-v2.xlsx"
NS = {"x": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}


def col_index(ref):
    letters = re.match(r"[A-Z]+", ref).group()
    index = 0
    for letter in letters:
        index = index * 26 + ord(letter) - 64
    return index - 1


def read_sheet(archive, sheet_name, shared_strings):
    root = ET.fromstring(archive.read(sheet_name))
    output = []
    for row in root.findall(".//x:sheetData/x:row", NS):
        values = {}
        for cell in row.findall("x:c", NS):
            value_node = cell.find("x:v", NS)
            value = "" if value_node is None else value_node.text
            if cell.attrib.get("t") == "s" and value:
                value = shared_strings[int(value)]
            values[col_index(cell.attrib["r"])] = value
        output.append((int(row.attrib["r"]), values))
    return output


with zipfile.ZipFile(SOURCE) as archive:
    shared_root = ET.fromstring(archive.read("xl/sharedStrings.xml"))
    strings = ["".join(node.text or "" for node in item.iter("{http://schemas.openxmlformats.org/spreadsheetml/2006/main}t")) for item in shared_root.findall("x:si", NS)]
    rows = read_sheet(archive, "xl/worksheets/sheet2.xml", strings)

for row_number, values in rows:
    if values.get(1) in {"Gift card", "Add Red Bean", "Water Cup", "Pistachio Frappe", "Taiyaki — FREE (B4G1 PROMO)"}:
        print(row_number, values)
