# Algorithm & Characteristic Matrix Generator (OUAF / CC&B / C2M / MDM)

Eliminate hours of manual UI clicking across Customer Classes, Service Agreement (SA) Types, Business Object (BO) States, and Characteristic Types. This tool ingests SQL/CSV extracts or XML configuration exports and generates:

1. **Multi-Tab Excel Workbook (`Algorithm_Characteristic_Matrix.xlsx`)**
   - **Master Algorithm Mapping:** Flat, filterable table of all plug-in rules, sequence numbers, and system events.
   - **Algorithm Cross-Matrix:** Visual grid mapping every Algorithm against every Customer Class, SA Type, and BO State.
   - **Characteristic Matrix:** Checkmark grid mapping Characteristic Types to valid system entities.
2. **Searchable Markdown Documentation (`Algorithm_Characteristic_Matrix.md`)**
   - Version-control-ready documentation including a **Reverse Lookup** table showing every place a given Algorithm is plugged in.
3. **Interactive HTML Search Explorer (`Algorithm_Characteristic_Explorer.html`)**
   - Zero-dependency browser dashboard with instant keyword filtering and entity-type dropdowns.

---

## Quick Start

### 1. Install Dependency (for Excel output)
```bash
pip install -r requirements.txt
```

### 2. Run on Included Sample Data (or Your Own Exports)
```bash
python matrix_generator.py --input sample_exports --output output
```

### 3. Extract Live Data from Your Environment
1. Open `extract_queries.sql` and run the queries against your Oracle Utilities database (`CI_CUST_CL_ALG`, `CI_SA_TYPE_ALG`, `F1_BUS_OBJ_STATUS_ALG`, `CI_CHAR_ENTITY`).
2. Save the query results as `.csv` files inside a folder (e.g., `my_exports/`).
3. Run:
   ```bash
   python matrix_generator.py --input my_exports --output output
   ```
