#!/usr/bin/env python3
"""
OUAF Algorithm & Characteristic Matrix Generator
Ingests SQL/CSV extracts or CMA/XML configuration exports from Oracle Utilities
(CC&B, C2M, MDM, WAM) and produces:
  1. A formatted, multi-tab Excel Workbook (.xlsx) with cross-reference matrices
  2. A clean, searchable Markdown documentation file (.md)
  3. An interactive standalone HTML search dashboard (.html)
"""

import argparse
import csv
import glob
import json
import os
import sys
import xml.etree.ElementTree as ET
from collections import defaultdict
from datetime import datetime

try:
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
    HAS_OPENPYXL = True
except ImportError:
    HAS_OPENPYXL = False


def parse_csv_file(filepath):
    records = []
    with open(filepath, mode="r", encoding="utf-8-sig") as f:
        reader = csv.DictReader(f)
        for row in reader:
            # Normalize keys
            norm = {k.strip().upper(): (v.strip() if v else "") for k, v in row.items() if k}
            if not norm.get("ENTITY_TYPE") or not norm.get("ENTITY_CODE"):
                continue
            records.append({
                "entity_type": norm.get("ENTITY_TYPE", "Unknown"),
                "entity_code": norm.get("ENTITY_CODE", ""),
                "entity_desc": norm.get("ENTITY_DESC", ""),
                "event_code": norm.get("SYSTEM_EVENT_CD", ""),
                "event_desc": norm.get("SYSTEM_EVENT_DESC", norm.get("SYSTEM_EVENT_CD", "")),
                "sequence": int(norm.get("SEQUENCE") or 0),
                "alg_code": norm.get("ALGORITHM_CD", ""),
                "alg_desc": norm.get("ALGORITHM_DESC", ""),
                "alg_type": norm.get("ALGORITHM_TYPE_CD", ""),
                "source_file": os.path.basename(filepath)
            })
    return records


def parse_xml_file(filepath):
    records = []
    tree = ET.parse(filepath)
    root = tree.getroot()
    fname = os.path.basename(filepath)

    # Customer Classes
    for cc in root.findall(".//customerClass"):
        code = cc.attrib.get("code", "")
        desc = cc.attrib.get("description", "")
        for alg in cc.findall("algorithm"):
            records.append({
                "entity_type": "Customer Class",
                "entity_code": code,
                "entity_desc": desc,
                "event_code": alg.attrib.get("eventCode", ""),
                "event_desc": alg.attrib.get("eventDesc", alg.attrib.get("eventCode", "")),
                "sequence": int(alg.attrib.get("seq", 0)),
                "alg_code": alg.attrib.get("algCode", ""),
                "alg_desc": alg.attrib.get("algDesc", ""),
                "alg_type": alg.attrib.get("algType", ""),
                "source_file": fname
            })

    # SA Types
    for sa in root.findall(".//saType"):
        div = sa.attrib.get("division", "")
        code = f"{div} / {sa.attrib.get('code', '')}" if div else sa.attrib.get("code", "")
        desc = sa.attrib.get("description", "")
        for alg in sa.findall("algorithm"):
            records.append({
                "entity_type": "SA Type",
                "entity_code": code,
                "entity_desc": desc,
                "event_code": alg.attrib.get("eventCode", ""),
                "event_desc": alg.attrib.get("eventDesc", alg.attrib.get("eventCode", "")),
                "sequence": int(alg.attrib.get("seq", 0)),
                "alg_code": alg.attrib.get("algCode", ""),
                "alg_desc": alg.attrib.get("algDesc", ""),
                "alg_type": alg.attrib.get("algType", ""),
                "source_file": fname
            })

    # Business Object States
    for bo in root.findall(".//businessObject"):
        bo_cd = bo.attrib.get("code", "")
        st_cd = bo.attrib.get("status", "")
        code = f"{bo_cd} [{st_cd}]" if st_cd else bo_cd
        desc = bo.attrib.get("description", "")
        for alg in bo.findall("algorithm"):
            records.append({
                "entity_type": "BO State",
                "entity_code": code,
                "entity_desc": desc,
                "event_code": alg.attrib.get("eventCode", ""),
                "event_desc": alg.attrib.get("eventDesc", alg.attrib.get("eventCode", "")),
                "sequence": int(alg.attrib.get("seq", 0)),
                "alg_code": alg.attrib.get("algCode", ""),
                "alg_desc": alg.attrib.get("algDesc", ""),
                "alg_type": alg.attrib.get("algType", ""),
                "source_file": fname
            })

    # Characteristic Types
    for ct in root.findall(".//characteristicType"):
        code = ct.attrib.get("code", "")
        desc = ct.attrib.get("description", "")
        cflag = ct.attrib.get("charTypeFlag", "")
        fk = ct.attrib.get("fkRef", "N/A")
        for ve in ct.findall("validEntity"):
            records.append({
                "entity_type": "Characteristic Type",
                "entity_code": code,
                "entity_desc": desc,
                "event_code": ve.attrib.get("entityCode", ""),
                "event_desc": ve.attrib.get("entityDesc", ""),
                "sequence": 0,
                "alg_code": cflag,
                "alg_desc": "Characteristic Value Type",
                "alg_type": fk,
                "source_file": fname
            })

    return records


def load_all_inputs(input_path):
    records = []
    files = []
    if os.path.isdir(input_path):
        files.extend(glob.glob(os.path.join(input_path, "*.csv")))
        files.extend(glob.glob(os.path.join(input_path, "*.xml")))
    elif os.path.isfile(input_path):
        files.append(input_path)
    else:
        raise FileNotFoundError(f"Input path not found: {input_path}")

    for fp in sorted(files):
        ext = os.path.splitext(fp)[1].lower()
        if ext == ".csv":
            records.extend(parse_csv_file(fp))
        elif ext == ".xml":
            records.extend(parse_xml_file(fp))

    # Deduplicate while preserving order
    seen = set()
    unique_records = []
    for r in records:
        key = (r["entity_type"], r["entity_code"], r["event_code"], r["sequence"], r["alg_code"])
        if key not in seen:
            seen.add(key)
            unique_records.append(r)

    unique_records.sort(key=lambda x: (x["entity_type"], x["entity_code"], x["event_code"], x["sequence"], x["alg_code"]))
    return unique_records


def generate_markdown(records, out_path):
    now = datetime.now().strftime("%Y-%m-%d %H:%M")
    alg_records = [r for r in records if r["entity_type"] != "Characteristic Type"]
    char_records = [r for r in records if r["entity_type"] == "Characteristic Type"]

    lines = [
        "# Oracle Utilities Algorithm & Characteristic Matrix",
        f"*Generated on {now} | Total Mappings: {len(records)}*",
        "",
        "## 1. Master Algorithm Plug-in Mapping",
        "| Entity Type | Entity Code | Entity Description | System Event | Seq | Algorithm Code | Algorithm Description | Algorithm Type |",
        "| :--- | :--- | :--- | :--- | :---: | :--- | :--- | :--- |"
    ]

    for r in alg_records:
        ev = f"{r['event_desc']} (`{r['event_code']}`)" if r['event_desc'] != r['event_code'] else f"`{r['event_code']}`"
        lines.append(
            f"| {r['entity_type']} | `{r['entity_code']}` | {r['entity_desc']} | {ev} | {r['sequence']} | **`{r['alg_code']}`** | {r['alg_desc']} | `{r['alg_type']}` |"
        )

    # Reverse Lookup: Where is each Algorithm Used?
    usage_map = defaultdict(list)
    alg_meta = {}
    for r in alg_records:
        alg_meta[r["alg_code"]] = (r["alg_desc"], r["alg_type"])
        usage_map[r["alg_code"]].append(
            f"{r['entity_type']}: **{r['entity_code']}** ({r['event_desc']} @ Seq {r['sequence']})"
        )

    lines.extend([
        "",
        "## 2. Reverse Lookup: Algorithm Usage Across System",
        "| Algorithm Code | Description | Usage Count | Plugged Into (Entity / Event / Seq) |",
        "| :--- | :--- | :---: | :--- |"
    ])
    for alg_cd in sorted(usage_map.keys()):
        desc, _ = alg_meta[alg_cd]
        usages = "<br>".join(usage_map[alg_cd])
        lines.append(f"| **`{alg_cd}`** | {desc} | {len(usage_map[alg_cd])} | {usages} |")

    # Characteristic Matrix
    if char_records:
        lines.extend([
            "",
            "## 3. Characteristic Type & Valid Entity Matrix",
            "| Characteristic Code | Description | Value Type | FK Reference | Valid Entities |",
            "| :--- | :--- | :--- | :--- | :--- |"
        ])
        char_groups = defaultdict(list)
        char_meta = {}
        for r in char_records:
            char_meta[r["entity_code"]] = (r["entity_desc"], r["alg_code"], r["alg_type"])
            char_groups[r["entity_code"]].append(f"{r['event_desc']} (`{r['event_code']}`)")

        for c_cd in sorted(char_groups.keys()):
            desc, ctype, fk = char_meta[c_cd]
            ents = ", ".join(char_groups[c_cd])
            lines.append(f"| **`{c_cd}`** | {desc} | {ctype} | `{fk}` | {ents} |")

    with open(out_path, "w", encoding="utf-8") as f:
        f.write("\n".join(lines) + "\n")


def generate_excel(records, out_path):
    if not HAS_OPENPYXL:
        print("Warning: openpyxl not installed. Skipping Excel generation. Run: pip install openpyxl")
        return

    wb = openpyxl.Workbook()
    # Remove default sheet
    wb.remove(wb.active)

    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True, size=11)
    zebra_fill = PatternFill(start_color="F2F6FA", end_color="F2F6FA", fill_type="solid")
    check_fill = PatternFill(start_color="D9EAD3", end_color="D9EAD3", fill_type="solid")
    check_font = Font(color="274E13", bold=True)
    thin_border = Border(
        left=Side(style="thin", color="D9D9D9"),
        right=Side(style="thin", color="D9D9D9"),
        top=Side(style="thin", color="D9D9D9"),
        bottom=Side(style="thin", color="D9D9D9")
    )

    def style_sheet(ws, headers, rows, center_cols=None):
        center_cols = center_cols or set()
        ws.append(headers)
        for col_idx in range(1, len(headers) + 1):
            cell = ws.cell(row=1, column=col_idx)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = thin_border
        ws.row_dimensions[1].height = 28

        for r_idx, row_data in enumerate(rows, start=2):
            ws.append(row_data)
            for c_idx in range(1, len(headers) + 1):
                cell = ws.cell(row=r_idx, column=c_idx)
                cell.border = thin_border
                if r_idx % 2 == 1:
                    cell.fill = zebra_fill
                if c_idx in center_cols:
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                else:
                    cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions

        for col in ws.columns:
            max_len = 0
            col_letter = get_column_letter(col[0].column)
            for cell in col:
                val = str(cell.value or "")
                max_len = max(max_len, min(len(val), 55))
            ws.column_dimensions[col_letter].width = max(max_len + 4, 14)

    alg_records = [r for r in records if r["entity_type"] != "Characteristic Type"]
    char_records = [r for r in records if r["entity_type"] == "Characteristic Type"]

    # Sheet 1: Master Plug-in Mapping
    ws1 = wb.create_sheet("Master Algorithm Mapping")
    s1_headers = [
        "Entity Type", "Entity Code", "Entity Description",
        "System Event Code", "System Event Description", "Sequence",
        "Algorithm Code", "Algorithm Description", "Algorithm Type", "Source File"
    ]
    s1_rows = [
        [
            r["entity_type"], r["entity_code"], r["entity_desc"],
            r["event_code"], r["event_desc"], r["sequence"],
            r["alg_code"], r["alg_desc"], r["alg_type"], r["source_file"]
        ]
        for r in alg_records
    ]
    style_sheet(ws1, s1_headers, s1_rows, center_cols={6})

    # Sheet 2: Cross-Tab Matrix (Algorithms x Entities)
    ws2 = wb.create_sheet("Algorithm Cross-Matrix")
    entities = sorted({f"{r['entity_type']}: {r['entity_code']}" for r in alg_records})
    algs = sorted({(r["alg_code"], r["alg_desc"]) for r in alg_records})
    lookup = defaultdict(list)
    for r in alg_records:
        ent_key = f"{r['entity_type']}: {r['entity_code']}"
        lookup[(r["alg_code"], ent_key)].append(f"{r['event_code']} (#{r['sequence']})")

    s2_headers = ["Algorithm Code", "Algorithm Description", "Total Plug-ins"] + entities
    s2_rows = []
    for alg_cd, alg_desc in algs:
        row = [alg_cd, alg_desc, 0]
        count = 0
        for ent in entities:
            matches = lookup.get((alg_cd, ent), [])
            if matches:
                count += len(matches)
                row.append(", ".join(matches))
            else:
                row.append("")
        row[2] = count
        s2_rows.append(row)

    style_sheet(ws2, s2_headers, s2_rows, center_cols=set(range(3, len(s2_headers) + 1)))
    # Highlight active matrix cells
    for r_idx in range(2, len(s2_rows) + 2):
        for c_idx in range(4, len(s2_headers) + 1):
            cell = ws2.cell(row=r_idx, column=c_idx)
            if cell.value:
                cell.fill = check_fill
                cell.font = check_font

    # Sheet 3: Characteristic Matrix
    if char_records:
        ws3 = wb.create_sheet("Characteristic Matrix")
        char_entities = sorted({f"{r['event_desc']} ({r['event_code']})" for r in char_records})
        chars = sorted({(r["entity_code"], r["entity_desc"], r["alg_code"], r["alg_type"]) for r in char_records})
        c_lookup = {(r["entity_code"], f"{r['event_desc']} ({r['event_code']})") for r in char_records}

        s3_headers = ["Characteristic Code", "Description", "Value Type", "FK Reference"] + char_entities
        s3_rows = []
        for c_cd, c_desc, c_type, fk in chars:
            row = [c_cd, c_desc, c_type, fk]
            for ce in char_entities:
                row.append("✓" if (c_cd, ce) in c_lookup else "")
            s3_rows.append(row)

        style_sheet(ws3, s3_headers, s3_rows, center_cols=set(range(5, len(s3_headers) + 1)))
        for r_idx in range(2, len(s3_rows) + 2):
            for c_idx in range(5, len(s3_headers) + 1):
                cell = ws3.cell(row=r_idx, column=c_idx)
                if cell.value == "✓":
                    cell.fill = check_fill
                    cell.font = check_font

    wb.save(out_path)


def generate_html_dashboard(records, out_path):
    data_json = json.dumps(records)
    html = f"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<title>OUAF Algorithm &amp; Characteristic Matrix Explorer</title>
<style>
  body {{ font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif; margin: 0; background: #f4f6f9; color: #1e293b; }}
  header {{ background: #0f2942; color: #fff; padding: 20px 32px; }}
  header h1 {{ margin: 0 0 6px 0; font-size: 22px; }}
  header p {{ margin: 0; color: #cbd5e1; font-size: 14px; }}
  .controls {{ display: flex; gap: 12px; padding: 16px 32px; background: #fff; border-bottom: 1px solid #e2e8f0; flex-wrap: wrap; }}
  input, select {{ padding: 9px 12px; border: 1px solid #cbd5e1; border-radius: 6px; font-size: 14px; }}
  input {{ flex: 1; min-width: 260px; }}
  .stats {{ padding: 10px 32px; font-size: 13px; color: #475569; }}
  .table-wrap {{ padding: 0 32px 32px 32px; overflow-x: auto; }}
  table {{ width: 100%; border-collapse: collapse; background: #fff; border-radius: 8px; overflow: hidden; box-shadow: 0 1px 3px rgba(0,0,0,0.08); }}
  th {{ background: #1e3a5f; color: #fff; text-align: left; padding: 12px 14px; font-size: 13px; position: sticky; top: 0; }}
  td {{ padding: 10px 14px; border-bottom: 1px solid #e2e8f0; font-size: 13px; }}
  tr:hover {{ background: #f8fafc; }}
  .badge {{ display: inline-block; padding: 3px 8px; border-radius: 12px; font-size: 11px; font-weight: 600; background: #e0f2fe; color: #0369a1; }}
  .badge-bo {{ background: #fef3c7; color: #b45309; }}
  .badge-sa {{ background: #dcfce7; color: #15803d; }}
  .badge-char {{ background: #f3e8ff; color: #7e22ce; }}
  code {{ background: #f1f5f9; padding: 2px 5px; border-radius: 4px; font-family: ui-monospace, monospace; font-size: 12px; }}
</style>
</head>
<body>
<header>
  <h1>Oracle Utilities Algorithm &amp; Characteristic Matrix</h1>
  <p>Instant cross-reference of Customer Classes, SA Types, BO States, and Characteristics</p>
</header>
<div class="controls">
  <input type="text" id="searchBox" placeholder="Search by Algorithm Code, Entity, Description, or Event..." onkeyup="renderTable()">
  <select id="typeFilter" onchange="renderTable()">
    <option value="">All Entity Types</option>
    <option value="Customer Class">Customer Class</option>
    <option value="SA Type">SA Type</option>
    <option value="BO State">BO State</option>
    <option value="Characteristic Type">Characteristic Type</option>
  </select>
</div>
<div class="stats" id="statsBar"></div>
<div class="table-wrap">
  <table>
    <thead>
      <tr>
        <th>Entity Type</th>
        <th>Entity Code</th>
        <th>Entity Description</th>
        <th>System Event / Valid Entity</th>
        <th>Seq</th>
        <th>Algorithm / Char Type</th>
        <th>Description</th>
        <th>Alg Type / FK Ref</th>
      </tr>
    </thead>
    <tbody id="matrixBody"></tbody>
  </table>
</div>
<script>
const DATA = {data_json};
function badgeClass(t) {{
  if (t === 'BO State') return 'badge badge-bo';
  if (t === 'SA Type') return 'badge badge-sa';
  if (t === 'Characteristic Type') return 'badge badge-char';
  return 'badge';
}}
function renderTable() {{
  const q = document.getElementById('searchBox').value.toLowerCase();
  const tf = document.getElementById('typeFilter').value;
  const filtered = DATA.filter(r => {{
    if (tf && r.entity_type !== tf) return false;
    if (!q) return true;
    return Object.values(r).some(v => String(v).toLowerCase().includes(q));
  }});
  document.getElementById('statsBar').textContent = `Showing ${{filtered.length}} of ${{DATA.length}} configuration mappings`;
  const tbody = document.getElementById('matrixBody');
  tbody.innerHTML = filtered.map(r => `
    <tr>
      <td><span class="${{badgeClass(r.entity_type)}}">${{r.entity_type}}</span></td>
      <td><code>${{r.entity_code}}</code></td>
      <td>${{r.entity_desc}}</td>
      <td>${{r.event_desc}} <code>${{r.event_code}}</code></td>
      <td>${{r.sequence || '-'}}</td>
      <td><strong><code>${{r.alg_code}}</code></strong></td>
      <td>${{r.alg_desc}}</td>
      <td><code>${{r.alg_type}}</code></td>
    </tr>
  `).join('');
}}
renderTable();
</script>
</body>
</html>
"""
    with open(out_path, "w", encoding="utf-8") as f:
        f.write(html)


def main():
    parser = argparse.ArgumentParser(description="Generate OUAF Algorithm & Characteristic Matrices from CSV/XML exports.")
    parser.add_argument("-i", "--input", default="sample_exports", help="Input file or directory containing CSV/XML extracts")
    parser.add_argument("-o", "--output", default="output", help="Output directory for generated matrices")
    args = parser.parse_args()

    os.makedirs(args.output, exist_ok=True)
    records = load_all_inputs(args.input)
    if not records:
        print("No valid configuration records found.")
        sys.exit(1)

    md_path = os.path.join(args.output, "Algorithm_Characteristic_Matrix.md")
    xlsx_path = os.path.join(args.output, "Algorithm_Characteristic_Matrix.xlsx")
    html_path = os.path.join(args.output, "Algorithm_Characteristic_Explorer.html")

    generate_markdown(records, md_path)
    generate_excel(records, xlsx_path)
    generate_html_dashboard(records, html_path)

    print(f"Successfully processed {len(records)} configuration mappings:")
    print(f"  - Markdown Matrix : {md_path}")
    if HAS_OPENPYXL:
        print(f"  - Excel Matrix    : {xlsx_path}")
    print(f"  - Searchable HTML : {html_path}")


if __name__ == "__main__":
    main()
