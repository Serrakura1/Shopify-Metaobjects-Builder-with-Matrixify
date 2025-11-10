import pandas as pd
import os
import re
import json

# === Path Settings ===
SOURCE_FILE = "./read-from/products.xlsx"
OUTPUT_FILE = "./result/metaobjects_ready.xlsx"

# === Source File Columns ===
COL_TITLE = "title_us (NEW)"
COL_SKU = "SKU"
COL_T1 = "specificationTable1_us"
COL_T2 = "specificationTable2_us"

# === Static Matrixify Values ===
DEF_HANDLE = "product_specification"
DEF_NAME = "Product specification"
STATUS = "Active"
COMMAND = "MERGE"

def is_blank(val):
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return True
    return str(val).strip() == ""

def to_slug(s: str):
    s = str(s).strip().lower()
    s = s.replace(" ", "-")
    s = re.sub(r"[^a-z0-9\-]", "-", s)
    s = re.sub(r"-{2,}", "-", s).strip("-")
    return s

def rt_from_text(text):
    """
    Converts plain text into Shopify Rich Text JSON.
    Features:
    - Bold the label (before ':' or ',')
    - Preserve line breaks: '\n'
    - Builds a single paragraph with multiple children
    """
    if is_blank(text):
        payload = {
            "type": "root",
            "children": [
                {"type": "paragraph", "children": [
                    {"type": "text", "value": ""}
                ]}
            ]
        }
        return json.dumps(payload, ensure_ascii=False)

    s = str(text).replace("\r\n", "\n").replace("\r", "\n")
    lines = s.split("\n")

    children = []

    for idx, line in enumerate(lines):
        original_line = line.strip()

        label = None
        value = None

        # Case 1: line contains colon
        if ":" in original_line:
            label, value = original_line.split(":", 1)
            label = label.strip()
            value = value.strip()
            sep = ": "

        # Case 2: line contains comma
        elif "," in original_line:
            label, value = original_line.split(",", 1)
            label = label.strip()
            value = value.strip()
            sep = ", "

        # Case 3: no label/value structure
        else:
            children.append({"type": "text", "value": original_line})
            if idx < len(lines) - 1:
                children.append({"type": "text", "value": "\n"})
            continue

        # Add bold label
        children.append({
            "type": "text",
            "value": label,
            "bold": True
        })

        # Separator + value
        children.append({
            "type": "text",
            "value": f"{sep}{value}"
        })

        # Add newline between rows
        if idx < len(lines) - 1:
            children.append({"type": "text", "value": "\n"})

    payload = {
        "type": "root",
        "children": [
            {"type": "paragraph", "children": children}
        ]
    }

    return json.dumps(payload, ensure_ascii=False)


# === Read Input File ===
if not os.path.exists(SOURCE_FILE):
    raise SystemExit(f"❌ File not found: {SOURCE_FILE}")

df = pd.read_excel(SOURCE_FILE, engine="openpyxl")

need_cols = [COL_TITLE, COL_SKU, COL_T1, COL_T2]
missing = [c for c in need_cols if c not in df.columns]
if missing:
    raise SystemExit(f"❌ Missing required columns in input file: {missing}")


# === Main Logic: Iterate from bottom to top ===
rows_out = []
row_counter = 1

parent_title = None
parent_t1 = None
parent_t2 = None

for i in range(len(df) - 1, -1, -1):
    row = df.iloc[i]

    title = row.get(COL_TITLE, "")
    sku = row.get(COL_SKU, "")
    t1 = row.get(COL_T1, "")
    t2 = row.get(COL_T2, "")

    has_title = not is_blank(title)
    has_sku = not is_blank(sku)
    has_t1 = not is_blank(t1)
    has_t2 = not is_blank(t2)

    # -------------------------------------------------------------
    # 1. PARENT PRODUCT (has title, no SKU)
    # -------------------------------------------------------------
    if has_title and not has_sku:
        parent_title = title
        parent_t1 = t1 if not is_blank(t1) else ""
        parent_t2 = t2 if not is_blank(t2) else ""
        continue

    # -------------------------------------------------------------
    # 2. SIMPLE PRODUCT (has title, has SKU)
    # -------------------------------------------------------------
    if has_title and has_sku:
        # Create metaobject only if T1/T2 exist
        if not has_t1 and not has_t2:
            continue

        product_name = f"{title} - {sku}"
        final_t1 = t1 if not is_blank(t1) else ""
        final_t2 = t2 if not is_blank(t2) else ""

        sku_slug = to_slug(sku)
        mo_handle = f"product-specification-{sku_slug}"

        # Add 3 rows
        rows_out.append({
            "Handle": mo_handle,
            "Command": COMMAND,
            "Display Name": product_name,
            "Status": STATUS,
            "Definition: Handle": DEF_HANDLE,
            "Definition: Name": DEF_NAME,
            "Row #": row_counter,
            "Field": "product_name",
            "Value": product_name,
        })
        row_counter += 1

        rows_out.append({
            "Handle": mo_handle,
            "Command": COMMAND,
            "Display Name": product_name,
            "Status": STATUS,
            "Definition: Handle": DEF_HANDLE,
            "Definition: Name": DEF_NAME,
            "Row #": row_counter,
            "Field": "table_1",
            "Value": rt_from_text(final_t1),
        })
        row_counter += 1

        rows_out.append({
            "Handle": mo_handle,
            "Command": COMMAND,
            "Display Name": product_name,
            "Status": STATUS,
            "Definition: Handle": DEF_HANDLE,
            "Definition: Name": DEF_NAME,
            "Row #": row_counter,
            "Field": "table_2",
            "Value": rt_from_text(final_t2),
        })
        row_counter += 1

        # Simple product should not become a parent
        parent_title = None
        parent_t1 = None
        parent_t2 = None
        continue

    # -------------------------------------------------------------
    # 3. VARIANT (SKU exists, title empty)
    # -------------------------------------------------------------
    if has_sku and not has_title:

        # Variant has no specs
        if not has_t1 and not has_t2:
            # If parent has specs → inherit
            if parent_title and (parent_t1 or parent_t2):
                final_t1 = parent_t1
                final_t2 = parent_t2
            else:
                # No specs anywhere → skip
                continue
        else:
            # Variant has own specs
            final_t1 = t1
            final_t2 = t2

        if parent_title is None:
            # Safety check (should not occur in proper datasets)
            continue

        product_name = f"{parent_title} - {sku}"
        sku_slug = to_slug(sku)
        mo_handle = f"product-specification-{sku_slug}"

        # Add 3 rows
        rows_out.append({
            "Handle": mo_handle,
            "Command": COMMAND,
            "Display Name": product_name,
            "Status": STATUS,
            "Definition: Handle": DEF_HANDLE,
            "Definition: Name": DEF_NAME,
            "Row #": row_counter,
            "Field": "product_name",
            "Value": product_name,
        })
        row_counter += 1

        rows_out.append({
            "Handle": mo_handle,
            "Command": COMMAND,
            "Display Name": product_name,
            "Status": STATUS,
            "Definition: Handle": DEF_HANDLE,
            "Definition: Name": DEF_NAME,
            "Row #": row_counter,
            "Field": "table_1",
            "Value": rt_from_text(final_t1),
        })
        row_counter += 1

        rows_out.append({
            "Handle": mo_handle,
            "Command": COMMAND,
            "Display Name": product_name,
            "Status": STATUS,
            "Definition: Handle": DEF_HANDLE,
            "Definition: Name": DEF_NAME,
            "Row #": row_counter,
            "Field": "table_2",
            "Value": rt_from_text(final_t2),
        })
        row_counter += 1

        continue


# === Output ===
if not rows_out:
    raise SystemExit("⚠️ No metaobjects found in dataset.")

out_df = pd.DataFrame(rows_out)

cols_order = [
    "Handle",
    "Command",
    "Display Name",
    "Status",
    "Definition: Handle",
    "Definition: Name",
    "Row #",
    "Field",
    "Value",
]

for c in out_df.columns:
    if c not in cols_order:
        cols_order.append(c)

out_df = out_df[cols_order]
out_df.to_excel(OUTPUT_FILE, index=False)

print(f"✅ Done: {OUTPUT_FILE}")
print(f"   ➕ Metaobject rows created: {len(out_df)}")
print(f"   🧱 Metaobjects count: {len(out_df)//3}")
