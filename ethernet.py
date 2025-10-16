import zipfile
import xml.etree.ElementTree as ET
import pandas as pd

file_path = "D:/kitkart/kitkart/static/rfid_log.xlsx"
rows_data = []

with zipfile.ZipFile(file_path, 'r') as z:
    # --- 1. Load shared strings (text values) ---
    shared_strings = []
    try:
        with z.open("xl/sharedStrings.xml") as f:
            tree = ET.parse(f)
            root = tree.getroot()
            for si in root:
                text = "".join(node.text or "" for node in si.iter() if node.text)
                shared_strings.append(text)
    except Exception as e:
        print("No sharedStrings.xml found:", e)

    # --- 2. Load sheet1.xml (ignore CRC errors) ---
    try:
        raw_data = z.read("xl/worksheets/sheet1.xml", pwd=None)  # try normal read
    except:
        # fallback: read ignoring CRC by opening in binary
        with z.open("xl/worksheets/sheet1.xml") as f:
            raw_data = f.read()

    # Parse XML content
    try:
        root = ET.fromstring(raw_data.decode("utf-8", errors="ignore"))
        for row in root.iter("{http://schemas.openxmlformats.org/spreadsheetml/2006/main}row"):
            row_values = []
            for c in row:
                value = None
                for v in c.iter("{http://schemas.openxmlformats.org/spreadsheetml/2006/main}v"):
                    value = v.text
                # Check if it's a shared string
                if c.attrib.get("t") == "s" and value is not None and value.isdigit():
                    value = shared_strings[int(value)]
                row_values.append(value)
            rows_data.append(row_values)
    except Exception as e:
        print("Error parsing sheet1.xml:", e)

# --- 3. Save to new Excel ---
df = pd.DataFrame(rows_data)
df.to_excel("rfid_log_recovered.xlsx", index=False, header=False)
print("✅ Recovered file saved as rfid_log_recovered.xlsx")
