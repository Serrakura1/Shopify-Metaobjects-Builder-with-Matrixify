# 🧱 Shopify Metaobjects Builder

This tool processes a product spreadsheet exported from **Matrixify** (or any SKU-based product catalog) and automatically generates **Shopify metaobjects** for product specifications.  
It also correctly formats specification tables as **Shopify Rich Text JSON**, including:

- line breaks (`\n`)
- bold labels (before `:` or `,`)
- multi-line paragraphs
- inheritance of parent → variant specification

Perfect for large catalogs with hundreds of variant-level technical specifications.

---

## ✨ Features

✔ Automatically detects *parent products*, *variants*, and *simple products*  
✔ Builds metaobject handles in the format:  
`product-specification-<sku>`  
✔ Converts plain text with line breaks into valid Shopify **Rich Text JSON**  
✔ Bold-formats labels (`Width: 10cm`)  
✔ Inherits specification from parent → variant when needed  
✔ Ignores products with no specification fields  
✔ Outputs a **Matrixify-ready Excel file**  
✔ 100% automatable (run via Python or simple `.bat`)

---

## 📥 Input File Requirements (products.xlsx)

Your input spreadsheet **must contain these columns**:

| Column name | Description |
|------------|-------------|
| `title_us (NEW)` | Product title (parent or simple product) |
| `SKU` | Variant SKU (unique identifier) |
| `specificationTable1_us` | First specification table (text) |
| `specificationTable2_us` | Second specification table (text) |

### Parent / Variant logic

| Case | `Title` | `SKU` | Result |
|------|---------|--------|--------|
| Parent | ✅ | ❌ | Stores title + tables for inheritance |
| Variant with its own tables | ❌ | ✅ | Creates metaobject |
| Variant without tables | ❌ | ✅ | Inherits parent’s tables |
| Simple product | ✅ | ✅ | Creates metaobject |
| No tables anywhere | — | — | Skipped |

---

## 🧠 How It Works (Concept)

Below is a simplified logic flow:

Read products.xlsx
│
▼
FOR each row from bottom to top:
IF row has Title but no SKU:
→ parent product (store parent specs)
IF row has Title and SKU:
→ simple product (create metaobject)
IF row has SKU but no Title:
→ variant (own specs or inherit from parent)
│
▼
Generate 3 rows per metaobject:
- product_name
- table_1 (Rich Text)
- table_2 (Rich Text)
│
▼
Export metaobjects_ready.xlsx

---

## 🧾 Rich Text Converter (How Formatting Works)

The script converts this:

Dimensions: 1.2m x 1.4m
Material, Solid steel
Weight: 8kg

Into Shopify Rich Text:

```json
{
 "type": "root",
 "children": [
  {
   "type": "paragraph",
   "children": [
     {"type":"text","value":"Dimensions","bold":true},
     {"type":"text","value":": 1.2m x 1.4m"},
     {"type":"text","value":"\n"},
     {"type":"text","value":"Material","bold":true},
     {"type":"text","value":", Solid steel"},
     {"type":"text","value":"\n"},
     {"type":"text","value":"Weight","bold":true},
     {"type":"text","value":": 8kg"}
   ]
  }
 ]
}
```

## ▶️ Running the Script

### Option 1 — Run directly
```bash
python build-metaobjects.py
```

### Option 2 — One-click BAT launcher (Windows)
run.bat
```bash
@echo off
C:\FULL\PATH\TO\python.exe build_metaobjects.py
pause
```

Find Python path (enter this command to yours command line - CMD/PowerShell):

```bash
where python
```

---

## 📤 Output File

The generated file:
```bash
/result/metaobjects_ready.xlsx
```

---

## Metaobjects

🧪 Example Metaobject Entry
```bash
Handle: product-specification-fa004
Display Name: Mattress - FA004
Definition: Handle: product_specification
Field: table_1
Value: { "type": "root", ... }
```

---

## ⚠️ Notes & Best Practices

SKU must be unique;
Parent rows MUST appear above their variants;
Empty tables at both levels → no metaobject created;
Rich Text fully preserves \n line breaks;
Bold labels only work for : and , formats;
Output is safe to re-import (Matrixify MERGE mode).

---

## 📦 Dependencies

Install required packages:

```bash
pip install pandas openpyxl
```

## 🧑‍💻 Author
### Created by Serrakura
#### GitHub: github.com/Serrakura1