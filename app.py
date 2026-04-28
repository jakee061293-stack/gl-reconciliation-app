import streamlit as st
from openpyxl import load_workbook
import re
from io import BytesIO

st.title("GL Reconciliation Tool")

def norm_name(name):
    return re.sub(r'\s+', '', name).lower()

def norm(v):
    if v is None:
        return ""
    try:
        return round(float(v), 2)
    except:
        return str(v).strip()

def key(row):
    return (norm(row[0].value), norm(row[1].value), norm(row[7].value), norm(row[8].value))

def is_header(row):
    txt = " ".join(str(c.value).lower() if c.value else "" for c in row)
    return "account:" in txt or "trx date" in txt

def find_totals(ws):
    for i, row in enumerate(ws.iter_rows(values_only=False), start=1):
        if any("totals" in str(c.value).lower() if c.value else "" for c in row):
            return i, row
    return None, None

def process(master_file, processed_file):
    master_wb = load_workbook(master_file)
    processed_wb = load_workbook(processed_file)

    proc_map = {norm_name(n): n for n in processed_wb.sheetnames}

    for m_name in master_wb.sheetnames:
        k = norm_name(m_name)
        if k not in proc_map:
            continue

        m_ws = master_wb[m_name]
        p_ws = processed_wb[proc_map[k]]

        m_rows = list(m_ws.iter_rows(values_only=False))
        p_rows = list(p_ws.iter_rows(values_only=False))

        m_end, _ = find_totals(m_ws)
        p_end, p_totals_row = find_totals(p_ws)

        master_lookup = {}
        for r in m_rows[2:m_end]:
            if is_header(r): continue
            master_lookup.setdefault(key(r), []).append(r)

        data_rows = []
        for r in p_rows:
            if is_header(r): continue
            if any("totals" in str(c.value).lower() if c.value else "" for c in r):
                break
            data_rows.append(r)

        m_ws.delete_rows(3, m_end - 2)

        ptr = 3
        for r in data_rows:
            k2 = key(r)
            mrow = master_lookup.get(k2, []).pop(0) if k2 in master_lookup and master_lookup[k2] else None

            m_ws.insert_rows(ptr)

            for c_idx, cell in enumerate(r, start=1):
                if mrow:
                    src = mrow[c_idx-1]
                    val = src.value
                else:
                    src = cell
                    val = cell.value

                new_cell = m_ws.cell(row=ptr, column=c_idx, value=val)
                if src.has_style:
                    new_cell._style = src._style

            ptr += 1

        # Replace totals
        m_total_idx, _ = find_totals(m_ws)
        for col_idx, cell in enumerate(p_totals_row, start=1):
            new_cell = m_ws.cell(row=m_total_idx, column=col_idx, value=cell.value)
            if cell.has_style:
                new_cell._style = cell._style

    output = BytesIO()
    master_wb.save(output)
    output.seek(0)
    return output


# UI
master_file = st.file_uploader("Upload Master File", type=["xlsx"])
processed_file = st.file_uploader("Upload Processed File", type=["xlsx"])

if master_file and processed_file:
    if st.button("Run Reconciliation"):
        result = process(master_file, processed_file)
        st.success("Done!")

        st.download_button(
            label="Download Result",
            data=result,
            file_name="FINAL_OUTPUT.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )
