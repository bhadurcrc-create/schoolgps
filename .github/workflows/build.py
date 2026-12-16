import html
import json
from pathlib import Path
import openpyxl

EXCEL_PATH = Path("19121105005_Students_Details 2026-27.xlsx")
HTML_PATH = Path("index.html")


def build_html():
    wb = openpyxl.load_workbook(EXCEL_PATH, data_only=True)
    sheet_name = "Students List" if "Students List" in wb.sheetnames else wb.sheetnames[0]
    ws = wb[sheet_name]

    title = ws.cell(1, 1).value or "List of All Students - 19121105005 (2026-27)"
    headers = [str(ws.cell(3, c).value).strip() for c in range(1, ws.max_column + 1)]

    records = []
    for r in range(4, ws.max_row + 1):
        row_dict = {}
        empty = True
        for c in range(1, ws.max_column + 1):
            val = ws.cell(r, c).value
            str_val = "" if val is None else str(val).strip()
            if str_val != "":
                empty = False
            row_dict[headers[c - 1]] = str_val
        if not empty:
            row_dict["S.No."] = len(records) + 1
            records.append(row_dict)

    all_columns = ["S.No."] + headers
    classes = sorted({r["Class"] for r in records if r.get("Class")})
    genders = sorted({r["Gender"] for r in records if r.get("Gender")})
    entry_statuses = sorted({r["Entry Status"] for r in records if r.get("Entry Status")})
    aadhaar_statuses = sorted({r["AADHAAR Validation Status"] for r in records if r.get("AADHAAR Validation Status")})

    total_students = len(records)
    male_count = sum(1 for r in records if r.get("Gender", "").lower() == "male")
    female_count = sum(1 for r in records if r.get("Gender", "").lower() == "female")
    verified_aadhaar = sum(1 for r in records if r.get("AADHAAR Validation Status", "").lower() == "verified")
    in_progress_count = sum(1 for r in records if r.get("Entry Status", "").lower() == "in-progress")

    html_content = f"""<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>{html.escape(str(title))}</title>
  <style>
    :root {{
      --primary: #1e3a8a;
      --accent: #0284c7;
      --bg: #f8fafc;
      --surface: #ffffff;
      --text: #0f172a;
      --text-muted: #64748b;
      --border: #e2e8f0;
      --success-bg: #dcfce7;
      --success-text: #166534;
      --warn-bg: #fef3c7;
      --warn-text: #92400e;
      --danger-bg: #fee2e2;
      --danger-text: #991b1b;
      --neutral-bg: #f1f5f9;
      --neutral-text: #475569;
    }}
    * {{ box-sizing: border-box; margin: 0; padding: 0; }}
    body {{
      font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, "Helvetica Neue", Arial, sans-serif;
      background-color: var(--bg);
      color: var(--text);
      line-height: 1.5;
      padding: 24px;
    }}
    .container {{ max-width: 100%; margin: 0 auto; }}
    header {{
      background: linear-gradient(135deg, #1e3a8a 0%, #1d4ed8 100%);
      color: #ffffff;
      padding: 24px 28px;
      border-radius: 12px;
      margin-bottom: 20px;
      box-shadow: 0 4px 12px rgba(30, 58, 138, 0.15);
      display: flex;
      flex-wrap: wrap;
      justify-content: space-between;
      align-items: center;
      gap: 16px;
    }}
    header h1 {{ font-size: 1.5rem; font-weight: 700; letter-spacing: -0.01em; }}
    header p {{ font-size: 0.9rem; color: #dbeafe; margin-top: 4px; }}
    .header-actions {{ display: flex; gap: 10px; flex-wrap: wrap; }}
    .btn {{
      padding: 9px 16px;
      border-radius: 8px;
      border: none;
      font-size: 0.875rem;
      font-weight: 600;
      cursor: pointer;
      transition: all 0.15s ease;
      display: inline-flex;
      align-items: center;
      gap: 6px;
    }}
    .btn-light {{ background: #ffffff; color: var(--primary); }}
    .btn-light:hover {{ background: #f1f5f9; }}
    .btn-outline {{
      background: rgba(255, 255, 255, 0.15);
      color: #ffffff;
      border: 1px solid rgba(255, 255, 255, 0.35);
    }}
    .btn-outline:hover {{ background: rgba(255, 255, 255, 0.25); }}
    .stats-grid {{
      display: grid;
      grid-template-columns: repeat(auto-fit, minmax(180px, 1fr));
      gap: 14px;
      margin-bottom: 20px;
    }}
    .stat-card {{
      background: var(--surface);
      border: 1px solid var(--border);
      border-radius: 10px;
      padding: 16px 20px;
      box-shadow: 0 1px 3px rgba(0, 0, 0, 0.04);
    }}
    .stat-label {{
      font-size: 0.78rem;
      text-transform: uppercase;
      letter-spacing: 0.04em;
      color: var(--text-muted);
      font-weight: 600;
    }}
    .stat-value {{ font-size: 1.65rem; font-weight: 700; color: var(--text); margin-top: 4px; }}
    .stat-sub {{ font-size: 0.8rem; color: var(--text-muted); margin-top: 2px; }}
    .controls-panel {{
      background: var(--surface);
      border: 1px solid var(--border);
      border-radius: 10px;
      padding: 16px 20px;
      margin-bottom: 16px;
      display: flex;
      flex-wrap: wrap;
      gap: 12px;
      align-items: center;
      box-shadow: 0 1px 3px rgba(0, 0, 0, 0.04);
    }}
    .control-group {{ display: flex; flex-direction: column; gap: 4px; min-width: 160px; }}
    .control-group.search-group {{ flex: 1; min-width: 240px; }}
    .control-group label {{
      font-size: 0.75rem;
      font-weight: 600;
      color: var(--text-muted);
      text-transform: uppercase;
      letter-spacing: 0.03em;
    }}
    input[type="text"], select {{
      padding: 8px 12px;
      border: 1px solid var(--border);
      border-radius: 7px;
      font-size: 0.875rem;
      color: var(--text);
      background: #fff;
      outline: none;
    }}
    input[type="text"]:focus, select:focus {{
      border-color: var(--accent);
      box-shadow: 0 0 0 3px rgba(2, 132, 199, 0.12);
    }}
    .btn-reset {{
      padding: 8px 14px;
      border-radius: 7px;
      border: 1px solid var(--border);
      background: #f8fafc;
      color: var(--text);
      font-size: 0.85rem;
      font-weight: 600;
      cursor: pointer;
      align-self: flex-end;
    }}
    .btn-reset:hover {{ background: #e2e8f0; }}
    .table-meta {{
      display: flex;
      justify-content: space-between;
      align-items: center;
      margin-bottom: 10px;
      font-size: 0.875rem;
      color: var(--text-muted);
    }}
    .table-wrapper {{
      background: var(--surface);
      border: 1px solid var(--border);
      border-radius: 10px;
      overflow-x: auto;
      max-height: 72vh;
      box-shadow: 0 1px 4px rgba(0, 0, 0, 0.05);
    }}
    table {{ width: 100%; border-collapse: collapse; font-size: 0.84rem; white-space: nowrap; }}
    thead th {{
      position: sticky;
      top: 0;
      z-index: 2;
      background: #1e293b;
      color: #ffffff;
      font-weight: 600;
      text-align: left;
      padding: 11px 14px;
      border-bottom: 2px solid #0f172a;
      cursor: pointer;
      user-select: none;
    }}
    thead th:hover {{ background: #334155; }}
    thead th:first-child, tbody td:first-child {{ position: sticky; left: 0; z-index: 1; }}
    thead th:first-child {{ z-index: 3; }}
    tbody td:first-child {{ background: inherit; font-weight: 600; color: var(--text-muted); }}
    tbody tr {{ background: #ffffff; border-bottom: 1px solid var(--border); }}
    tbody tr:nth-child(even) {{ background: #f8fafc; }}
    tbody tr:hover {{ background: #eff6ff; }}
    tbody td {{ padding: 9px 14px; color: var(--text); }}
    .badge {{ display: inline-block; padding: 2px 8px; border-radius: 9999px; font-size: 0.76rem; font-weight: 600; }}
    .badge-success {{ background: var(--success-bg); color: var(--success-text); }}
    .badge-warn {{ background: var(--warn-bg); color: var(--warn-text); }}
    .badge-danger {{ background: var(--danger-bg); color: var(--danger-text); }}
    .badge-neutral {{ background: var(--neutral-bg); color: var(--neutral-text); }}
    .empty-state {{ text-align: center; padding: 36px 16px; color: var(--text-muted); font-size: 0.95rem; }}
    @media print {{
      body {{ padding: 0; background: #fff; }}
      .controls-panel, .header-actions {{ display: none !important; }}
      .table-wrapper {{ max-height: none; overflow: visible; box-shadow: none; border: 1px solid #cbd5e1; }}
      table {{ font-size: 0.7rem; }}
    }}
  </style>
</head>
<body>
  <div class="container">
    <header>
      <div>
        <h1>{html.escape(str(title))}</h1>
        <p>UDISE Code: 19121105005 &bull; Academic Session: 2026-27 &bull; Sheet: {html.escape(sheet_name)}</p>
      </div>
      <div class="header-actions">
        <button class="btn btn-light" onclick="exportVisibleCSV()">Download Filtered CSV</button>
        <button class="btn btn-outline" onclick="window.print()">Print / Save PDF</button>
      </div>
    </header>

    <section class="stats-grid">
      <div class="stat-card">
        <div class="stat-label">Total Students</div>
        <div class="stat-value">{total_students}</div>
        <div class="stat-sub">Enrolled in 2026-27</div>
      </div>
      <div class="stat-card">
        <div class="stat-label">Boys / Girls</div>
        <div class="stat-value">{male_count} / {female_count}</div>
        <div class="stat-sub">Male vs Female split</div>
      </div>
      <div class="stat-card">
        <div class="stat-label">AADHAAR Verified</div>
        <div class="stat-value">{verified_aadhaar}</div>
        <div class="stat-sub">Out of {total_students} students</div>
      </div>
      <div class="stat-card">
        <div class="stat-label">Entry In-Progress</div>
        <div class="stat-value">{in_progress_count}</div>
        <div class="stat-sub">{total_students - in_progress_count} Not Started</div>
      </div>
    </section>

    <section class="controls-panel">
      <div class="control-group search-group">
        <label for="searchInput">Search Students</label>
        <input type="text" id="searchInput" placeholder="Search by Name, PEN, State Code, Father/Mother Name, AADHAAR..." oninput="applyFilters()" />
      </div>
      <div class="control-group">
        <label for="classFilter">Class</label>
        <select id="classFilter" onchange="applyFilters()">
          <option value="">All Classes</option>
          {''.join(f'<option value="{html.escape(c)}">{html.escape(c)}</option>' for c in classes)}
        </select>
      </div>
      <div class="control-group">
        <label for="genderFilter">Gender</label>
        <select id="genderFilter" onchange="applyFilters()">
          <option value="">All Genders</option>
          {''.join(f'<option value="{html.escape(g)}">{html.escape(g)}</option>' for g in genders)}
        </select>
      </div>
      <div class="control-group">
        <label for="aadhaarFilter">AADHAAR Status</label>
        <select id="aadhaarFilter" onchange="applyFilters()">
          <option value="">All Statuses</option>
          {''.join(f'<option value="{html.escape(a)}">{html.escape(a)}</option>' for a in aadhaar_statuses)}
        </select>
      </div>
      <div class="control-group">
        <label for="entryFilter">Entry Status</label>
        <select id="entryFilter" onchange="applyFilters()">
          <option value="">All Entry Statuses</option>
          {''.join(f'<option value="{html.escape(e)}">{html.escape(e)}</option>' for e in entry_statuses)}
        </select>
      </div>
      <button class="btn-reset" onclick="resetFilters()">Reset</button>
    </section>

    <div class="table-meta">
      <span id="rowCountLabel">Showing {total_students} of {total_students} students</span>
      <span>Tip: Click any column header to sort</span>
    </div>

    <div class="table-wrapper">
      <table id="studentsTable">
        <thead>
          <tr>
            {''.join(f'<th onclick="sortTable({idx})">{html.escape(col)} &#8597;</th>' for idx, col in enumerate(all_columns))}
          </tr>
        </thead>
        <tbody id="tableBody"></tbody>
      </table>
    </div>
  </div>

  <script>
    const columns = {json.dumps(all_columns)};
    const studentsData = {json.dumps(records)};
    let filteredData = [...studentsData];
    let sortColIndex = -1;
    let sortAsc = true;

    function formatCell(col, val) {{
      if (val === null || val === undefined || val === "") return "";
      const escaped = String(val)
        .replace(/&/g, "&amp;")
        .replace(/</g, "&lt;")
        .replace(/>/g, "&gt;")
        .replace(/"/g, "&quot;");

      if (col === "AADHAAR Validation Status") {{
        if (val === "Verified") return `<span class="badge badge-success">${{escaped}}</span>`;
        if (val === "Validation failed") return `<span class="badge badge-danger">${{escaped}}</span>`;
        return `<span class="badge badge-warn">${{escaped}}</span>`;
      }}
      if (col === "Entry Status") {{
        if (val === "Completed") return `<span class="badge badge-success">${{escaped}}</span>`;
        if (val === "In-Progress") return `<span class="badge badge-warn">${{escaped}}</span>`;
        return `<span class="badge badge-neutral">${{escaped}}</span>`;
      }}
      if (col === "Gender") {{
        return `<span class="badge badge-neutral">${{escaped}}</span>`;
      }}
      return escaped;
    }}

    function renderTable(data) {{
      const tbody = document.getElementById("tableBody");
      const rowCountLabel = document.getElementById("rowCountLabel");
      rowCountLabel.textContent = `Showing ${{data.length}} of ${{studentsData.length}} students`;

      if (data.length === 0) {{
        tbody.innerHTML = `<tr><td colspan="${{columns.length}}" class="empty-state">No matching student records found.</td></tr>`;
        return;
      }}

      tbody.innerHTML = data.map(row => {{
        const cells = columns.map(col => `<td>${{formatCell(col, row[col])}}</td>`).join("");
        return `<tr>${{cells}}</tr>`;
      }}).join("");
    }}

    function applyFilters() {{
      const query = document.getElementById("searchInput").value.trim().toLowerCase();
      const cls = document.getElementById("classFilter").value;
      const gender = document.getElementById("genderFilter").value;
      const aadhaar = document.getElementById("aadhaarFilter").value;
      const entry = document.getElementById("entryFilter").value;

      filteredData = studentsData.filter(row => {{
        if (cls && row["Class"] !== cls) return false;
        if (gender && row["Gender"] !== gender) return false;
        if (aadhaar && row["AADHAAR Validation Status"] !== aadhaar) return false;
        if (entry && row["Entry Status"] !== entry) return false;
        if (query) {{
          const match = columns.some(col => String(row[col] || "").toLowerCase().includes(query));
          if (!match) return false;
        }}
        return true;
      }});
      renderTable(filteredData);
    }}

    function resetFilters() {{
      document.getElementById("searchInput").value = "";
      document.getElementById("classFilter").value = "";
      document.getElementById("genderFilter").value = "";
      document.getElementById("aadhaarFilter").value = "";
      document.getElementById("entryFilter").value = "";
      filteredData = [...studentsData];
      renderTable(filteredData);
    }}

    function sortTable(colIdx) {{
      const colName = columns[colIdx];
      if (sortColIndex === colIdx) {{
        sortAsc = !sortAsc;
      }} else {{
        sortColIndex = colIdx;
        sortAsc = true;
      }}
      filteredData.sort((a, b) => {{
        const valA = a[colName] ?? "";
        const valB = b[colName] ?? "";
        if (typeof valA === "number" && typeof valB === "number") {{
          return sortAsc ? valA - valB : valB - valA;
        }}
        return sortAsc
          ? String(valA).localeCompare(String(valB), undefined, {{ numeric: true }})
          : String(valB).localeCompare(String(valA), undefined, {{ numeric: true }});
      }});
      renderTable(filteredData);
    }}

    function exportVisibleCSV() {{
      const csvRows = [columns.join(",")];
      filteredData.forEach(row => {{
        const line = columns.map(col => `"${{String(row[col] ?? "").replace(/"/g, '""')}}"`).join(",");
        csvRows.push(line);
      }});
      const blob = new Blob([csvRows.join("\\n")], {{ type: "text/csv;charset=utf-8;" }});
      const url = URL.createObjectURL(blob);
      const a = document.createElement("a");
      a.href = url;
      a.download = "19121105005_Students_Details_2026-27_filtered.csv";
      a.click();
      URL.revokeObjectURL(url);
    }}

    renderTable(filteredData);
  </script>
</body>
</html>
"""

    HTML_PATH.write_text(html_content, encoding="utf-8")
    print(f"Generated {HTML_PATH} with {len(records)} records.")


if __name__ == "__main__":
    build_html()
