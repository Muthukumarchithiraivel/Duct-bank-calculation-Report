import streamlit as st
import pandas as pd
import plotly.graph_objects as go
import math
import io
from fpdf import FPDF

# --- INITIAL CONFIG ---
st.set_page_config(page_title="Jacobs Duct Bank Pro", layout="wide")
st.title("🏗️ Professional Trench Design System")

# --- SIDEBAR: GLOBAL SETTINGS ---
st.sidebar.header("Engineering Parameters")
encasement_cover = st.sidebar.number_input("Standard Side/Top/Bottom Cover (mm)", value=100)
duct_spacing = st.sidebar.number_input("Spacing Between Items (mm)", value=150)
fill_limit = st.sidebar.slider("Max Filling % (Ducts Only)", 10, 60, 40)
spare_duct_pct = st.sidebar.slider("Spare Capacity %", 0, 100, 20)

# --- HELPER: GEOMETRY ---
def get_area(dia):
    try: return (math.pi * (float(dia)**2)) / 4
    except: return 0

# --- FIXED: EXCEL EXPORT (EXACT BROWSER MATCH) ---
def export_all_to_excel(all_data_list):
    output = io.BytesIO()
    workbook = pd.ExcelWriter(output, engine='xlsxwriter')
    
    ws = workbook.book.add_worksheet('Engineering Report')
    ws.activate() 
    
    fmt_header = workbook.book.add_format({
        'bold': True, 'bg_color': '#FFFF00', 'font_color': 'black',
        'border': 1, 'align': 'center', 'valign': 'vcenter'
    })
    fmt_cell = workbook.book.add_format({
        'border': 1, 'align': 'center', 'valign': 'vcenter', 'text_wrap': True, 'font_size': 10
    })
    
    headers = ["Bank Ref", "Type", "Arrangement", "Ref/Pos", "Cable ID", "Fed From", "Fed To", "Cable Size", "Cable OD", "Filling %"]
    for i, h in enumerate(headers):
        ws.write(0, i, h, fmt_header)

    curr_row = 1
    for data in all_data_list:
        df = data['df']
        tag, dtype, size = data['tag'], data['dtype'], data['size']
        total_bank_rows = len(df)
        
        if total_bank_rows > 1:
            ws.merge_range(curr_row, 0, curr_row + total_bank_rows - 1, 0, tag, fmt_cell)
            ws.merge_range(curr_row, 1, curr_row + total_bank_rows - 1, 1, dtype, fmt_cell)
            ws.merge_range(curr_row, 2, curr_row + total_bank_rows - 1, 2, size, fmt_cell)
        else:
            ws.write(curr_row, 0, tag, fmt_cell)
            ws.write(curr_row, 1, dtype, fmt_cell)
            ws.write(curr_row, 2, size, fmt_cell)
        
        duct_groups = df.groupby('Duct Ref', sort=False)
        duct_start_row = curr_row
        for ref, group in duct_groups:
            g_len = len(group)
            fill_val = group.iloc[0]['Filling %']
            
            if g_len > 1:
                ws.merge_range(duct_start_row, 3, duct_start_row + g_len - 1, 3, ref, fmt_cell)
                ws.merge_range(duct_start_row, 9, duct_start_row + g_len - 1, 9, fill_val, fmt_cell)
            else:
                ws.write(duct_start_row, 3, ref, fmt_cell)
                ws.write(duct_start_row, 9, fill_val, fmt_cell)
            
            for i in range(g_len):
                row_data = group.iloc[i]
                ws.write(duct_start_row + i, 4, row_data['Cable ID'], fmt_cell)
                ws.write(duct_start_row + i, 5, row_data['Fed From'], fmt_cell)
                ws.write(duct_start_row + i, 6, row_data['Fed To'], fmt_cell)
                ws.write(duct_start_row + i, 7, row_data['Cable Size'], fmt_cell)
                ws.write(duct_start_row + i, 8, row_data['Cable OD'], fmt_cell)
            
            duct_start_row += g_len
        curr_row += total_bank_rows

    ws.set_column(0, 9, 18)
    full_df = pd.concat([d['df'] for d in all_data_list])
    full_df.to_excel(workbook, index=False, sheet_name='Summary')
    workbook.close()
    return output.getvalue()

# --- UPDATED PDF EXPORT: STRICT MERGED CELLS + CENTER MIDDLE ALIGN ---
def export_all_to_pdf(all_data_list):
    pdf = FPDF(orientation='L', unit='mm', format='A3')
    pdf.set_auto_page_break(auto=True, margin=20)
    pdf.add_page()
    
    pdf.set_font("Arial", 'B', 22)
    pdf.cell(0, 20, "PROJECT ENGINEERING DUCT BANK REPORT", ln=True, align='C')
    pdf.ln(5)

    # Column widths (Total ~380mm)
    w = [35, 30, 30, 25, 35, 65, 65, 45, 25, 25]
    headers = ["Bank Ref", "Type", "Arrng", "Ref", "Cable ID", "Fed From", "Fed To", "Cable Size", "OD", "Fill%"]
    row_h = 10 

    for data in all_data_list:
        # Draw Header
        pdf.set_font("Arial", 'B', 11)
        pdf.set_fill_color(30, 41, 59); pdf.set_text_color(255, 255, 255)
        for i, h in enumerate(headers):
            pdf.cell(w[i], 12, h, border=1, align='C', fill=True)
        pdf.ln()
        
        pdf.set_text_color(0, 0, 0); pdf.set_font("Arial", '', 10)
        df = data['df']
        duct_groups = df.groupby('Duct Ref', sort=False)
        
        # Calculate total bank height to merge first 3 columns
        total_bank_h = len(df) * row_h
        
        # Start coordinates for the Bank block
        base_x = pdf.get_x()
        base_y = pdf.get_y()

        # Check for page break before starting a bank
        if base_y + total_bank_h > 260:
            pdf.add_page()
            base_y = pdf.get_y()

        # 1. MERGED BANK COLUMNS (A, B, C) - Middle Aligned by using full height
        pdf.set_xy(base_x, base_y)
        pdf.cell(w[0], total_bank_h, data['tag'], border=1, align='C')
        pdf.cell(w[1], total_bank_h, data['dtype'], border=1, align='C')
        pdf.cell(w[2], total_bank_h, data['size'], border=1, align='C')

        current_duct_y = base_y
        
        for ref, group in duct_groups:
            g_len = len(group)
            group_h = g_len * row_h
            fill_val = group.iloc[0]['Filling %']
            
            # 2. MERGED DUCT COLUMNS (D and J)
            # Ref/Pos column
            pdf.set_xy(base_x + sum(w[:3]), current_duct_y)
            pdf.cell(w[3], group_h, ref, border=1, align='C')
            
            # Filling % column
            pdf.set_xy(base_x + sum(w[:9]), current_duct_y)
            pdf.cell(w[9], group_h, fill_val, border=1, align='C')
            
            # 3. INDIVIDUAL CABLE ROWS (E to I)
            for i in range(g_len):
                row_data = group.iloc[i]
                pdf.set_xy(base_x + sum(w[:4]), current_duct_y + (i * row_h))
                
                pdf.cell(w[4], row_h, str(row_data['Cable ID']), border=1, align='C')
                pdf.cell(w[5], row_h, str(row_data['Fed From'])[:38], border=1, align='C')
                pdf.cell(w[6], row_h, str(row_data['Fed To'])[:38], border=1, align='C')
                pdf.cell(w[7], row_h, str(row_data['Cable Size']), border=1, align='C')
                pdf.cell(w[8], row_h, str(row_data['Cable OD']), border=1, align='C')
            
            current_duct_y += group_h

        # Move cursor to the bottom of the bank for the next block
        pdf.set_xy(base_x, base_y + total_bank_h)
        pdf.ln(15)
        
    return pdf.output(dest='S').encode('latin-1')

# --- HELPER: HTML TABLE ---
def display_merged_table(report_df, bank_tag, bank_size, dtype):
    total_rows = len(report_df)
    html = f"""
    <style>
        .merged-table {{ width: 100%; border-collapse: collapse; font-family: 'Segoe UI', sans-serif; font-size: 12px; }}
        .merged-table th {{ background-color: #1e293b; color: white; border: 1px solid #dee2e6; padding: 8px; text-align: center; }}
        .merged-table td {{ border: 1px solid #dee2e6; padding: 6px; text-align: center; vertical-align: middle; background-color: white; }}
    </style>
    <table class="merged-table">
        <thead>
            <tr>
                <th>Bank Ref</th><th>Type</th><th>Arrangement</th><th>Ref/Pos</th>
                <th>Cable ID</th><th>Fed From</th><th>Fed To</th><th>Cable Size</th>
                <th>Cable OD</th><th>Filling %</th>
            </tr>
        </thead>
        <tbody>
    """
    groups = report_df.groupby('Duct Ref', sort=False)
    row_count = 0
    for ref, group in groups:
        g_size = len(group)
        for i in range(g_size):
            row = group.iloc[i]
            html += "<tr>"
            if row_count == 0:
                html += f'<td rowspan="{total_rows}" style="font-weight: bold;">{bank_tag}</td>'
                html += f'<td rowspan="{total_rows}">{dtype}</td>'
                html += f'<td rowspan="{total_rows}">{bank_size}</td>'
            if i == 0:
                html += f'<td rowspan="{g_size}" style="background-color: #f8fafc; font-weight:bold;">{row["Duct Ref"]}</td>'
            html += f'<td>{row["Cable ID"]}</td><td>{row["Fed From"]}</td><td>{row["Fed To"]}</td>'
            html += f'<td>{row["Cable Size"]}</td><td>{row["Cable OD"]}</td>'
            if i == 0:
                html += f'<td rowspan="{g_size}">{row["Filling %"]}</td>'
            row_count += 1
    st.markdown(html + "</tbody></table>", unsafe_allow_html=True)

# --- HELPER: GREEN DIMENSION ARROW ---
def add_green_dim(fig, x0, y0, x1, y1, txt, orient='V'):
    color = "#2e7d32" 
    fig.add_annotation(x=x1, y=y1, ax=x0, ay=y0, xref="x", yref="y", axref="x", ayref="y", 
                       showarrow=True, arrowhead=2, arrowcolor=color, arrowwidth=1.5)
    fig.add_annotation(x=x0, y=y0, ax=x1, ay=y1, xref="x", yref="y", axref="x", ayref="y", 
                       showarrow=True, arrowhead=2, arrowcolor=color, arrowwidth=1.5)
    fig.add_shape(type="line", x0=x0, y0=y0, x1=x1, y1=y1, line=dict(color=color, width=1, dash='dash'))
    
    if orient == 'V':
        fig.add_annotation(x=x0-50, y=(y0+y1)/2, text=f"<b>{int(txt)}</b>", showarrow=False, font=dict(color=color, size=12))
    else:
        fig.add_annotation(x=(x0+x1)/2, y=y0-50, text=f"<b>{int(txt)}</b>", showarrow=False, font=dict(color=color, size=12))

# --- MAIN VISUALIZATION ENGINE ---
def draw_professional_trench(ducts_list, layers, cover, spacing, dtype, tag):
    rows = max(1, int(layers))
    cols = math.ceil(len(ducts_list) / rows)
    max_d = max([d['dia'] for d in ducts_list]) if ducts_list else 100
    effective_h_space = 100 if dtype == "DIRECT" else max_d
    stagger_shift = (spacing + max_d) / 2 if dtype == "DIRECT" and rows > 1 else 0
    raw_w = (cols * max_d) + ((cols - 1) * spacing) + (2 * cover) + (stagger_shift if dtype=="DIRECT" else 0)
    bank_w = math.ceil(raw_w / 100) * 100
    extra_width_padding = (bank_w - raw_w) / 2
    adj_cover_x = cover + extra_width_padding
    item_zone_h = (rows * effective_h_space) + ((rows - 1) * spacing)
    encasement_h = item_zone_h + (2 * cover) 
    slab_gap, tape_gap, ground_gap = 100, 300, 300 
    total_depth = encasement_h + slab_gap + tape_gap + ground_gap

    fig = go.Figure()
    fig.add_shape(type="rect", x0=0, y0=0, x1=bank_w, y1=total_depth, fillcolor="rgba(240,240,240,0.05)", line=dict(width=1, dash="dot", color="grey"))
    fig.add_shape(type="line", x0=-200, y0=total_depth, x1=bank_w+200, y1=total_depth, line=dict(color="black", width=2.5))
    fig.add_annotation(x=bank_w+210, y=total_depth, text="Finished ground line", showarrow=False, xanchor="left", font=dict(size=13))
    enc_color = "#f8fafc" if dtype == "CONCRETE" else "#fefce8"
    enc_label = "14:1 Sand cement encasement" if dtype == "CONCRETE" else "14:1 sand / cement mix"
    fig.add_shape(type="rect", x0=0, y0=0, x1=bank_w, y1=encasement_h, fillcolor=enc_color, line=dict(color="black", width=2))
    fig.add_annotation(x=bank_w + 210, y=encasement_h/2, text=enc_label, showarrow=False, xanchor="left", font=dict(size=12))
    slab_y = encasement_h + slab_gap
    fig.add_shape(type="rect", x0=5, y0=slab_y-20, x1=bank_w-5, y1=slab_y, fillcolor="#334155", line_width=0)
    fig.add_annotation(x=bank_w + 210, y=slab_y, text="Concrete danger slab", showarrow=False, xanchor="left", font=dict(size=12))
    tape_y = slab_y + tape_gap
    fig.add_shape(type="line", x0=0, y0=tape_y, x1=bank_w, y1=tape_y, line=dict(color="orange", width=1.5, dash="dash"))
    fig.add_annotation(x=bank_w + 210, y=tape_y, text="Orange warning tape", showarrow=False, xanchor="left", font=dict(size=12))
    fig.add_annotation(x=bank_w/2, y=tape_y + 150, text="Back fill", showarrow=False, font=dict(size=15, color="#64748b"))

    for i, d in enumerate(ducts_list):
        r_idx = i // cols
        c_idx = i % cols
        row_shift = stagger_shift if (dtype == "DIRECT" and r_idx % 2 != 0) else 0
        cx = adj_cover_x + (max_d / 2) + (c_idx * (max_d + spacing)) + row_shift
        cy = cover + (effective_h_space / 2) + (r_idx * (effective_h_space + spacing))
        fig.add_shape(type="circle", x0=cx-d['dia']/2, y0=cy-d['dia']/2, x1=cx+d['dia']/2, y1=cy+d['dia']/2, 
                       fillcolor="white" if dtype=="CONCRETE" else "#0f172a", line_color="black", line_width=1.5)
        fig.add_shape(type="line", x0=cx-12, y0=cy, x1=cx+12, y1=cy, line=dict(color="grey", width=0.8))
        fig.add_shape(type="line", x0=cx, y0=cy-12, x1=cx, y1=cy+12, line=dict(color="grey", width=0.8))
        fig.add_annotation(x=cx, y=cy - d['dia']/2 - 30, text=f"<b>{d['ref']}</b>", showarrow=False, font=dict(size=11))
        if dtype == "CONCRETE" and d['cables']:
            ring_r = (d['dia']/2) * 0.45
            for j, c in enumerate(d['cables']):
                ang = 2 * math.pi * j / len(d['cables'])
                ox, oy = (ring_r * math.cos(ang), ring_r * math.sin(ang)) if len(d['cables']) > 1 else (0,0)
                fig.add_shape(type="circle", x0=cx+ox-c['od']/2, y0=cy+oy-c['od']/2, x1=cx+ox+c['od']/2, y1=cy+oy+c['od']/2, fillcolor="#1e293b", line_width=0)
        elif not d['cables']:
             fig.add_annotation(x=cx, y=cy, text="+", showarrow=False, font=dict(color="grey", size=18))
        c_info = "<br>".join([f"• {c['id']} ({c['size']})" for c in d['cables']]) if d['cables'] else "EMPTY / SPARE"
        hover_html = f"<span style='font-size:22px; font-family:Arial Black;'>REF: {d['ref']}</span><br><br><span style='font-size:16px;'>{c_info}</span>"
        fig.add_trace(go.Scatter(x=[cx], y=[cy], mode='markers', marker=dict(size=max_d*0.6, color='rgba(0,0,0,0)'),
                                 text=hover_html, hoverinfo="text", hoverlabel=dict(bgcolor="white", bordercolor="black")))

    dim_x_off, dim_y_off = -120, -120 
    add_green_dim(fig, dim_x_off, 0, dim_x_off, cover, cover)
    current_y = cover
    for r in range(rows):
        add_green_dim(fig, dim_x_off, current_y, dim_x_off, current_y + effective_h_space, effective_h_space)
        current_y += effective_h_space
        if r < rows - 1:
            add_green_dim(fig, dim_x_off, current_y, dim_x_off, current_y + spacing, spacing)
            current_y += spacing
    add_green_dim(fig, dim_x_off, encasement_h - cover, dim_x_off, encasement_h, cover)
    add_green_dim(fig, dim_x_off, encasement_h, dim_x_off, slab_y, slab_gap)
    add_green_dim(fig, dim_x_off, slab_y, dim_x_off, tape_y, tape_gap)
    add_green_dim(fig, dim_x_off, tape_y, dim_x_off, total_depth, ground_gap)
    add_green_dim(fig, 0, dim_y_off, adj_cover_x, dim_y_off, adj_cover_x, 'H')
    current_x = adj_cover_x
    for c in range(cols):
        add_green_dim(fig, current_x, dim_y_off, current_x + max_d, dim_y_off, max_d, 'H')
        current_x += max_d
        if c < cols - 1:
            add_green_dim(fig, current_x, dim_y_off, current_x + spacing, dim_y_off, spacing, 'H')
            current_x += spacing
    add_green_dim(fig, bank_w - adj_cover_x, dim_y_off, bank_w, dim_y_off, adj_cover_x, 'H')

    fig.update_layout(showlegend=False, plot_bgcolor='white', width=1200, height=1000, margin=dict(r=250),
                      xaxis=dict(visible=False, range=[-400, bank_w + 500]),
                      yaxis=dict(visible=False, scaleanchor="x", scaleratio=1, range=[-300, total_depth + 200]))
    return fig, bank_w, total_depth

# --- MAIN APP LOGIC ---
c1, c2 = st.columns(2)
with c1: master_file = st.file_uploader("1. Cable Database", type=["xlsx"])
with c2: mapping_file = st.file_uploader("2. Duct Mapping File", type=["xlsx"])

if master_file and mapping_file:
    xl_m, xl_d = pd.ExcelFile(master_file), pd.ExcelFile(mapping_file)
    s1, s2 = st.columns(2)
    with s1: m_sheet = st.selectbox("Select Master Sheet", xl_m.sheet_names); df_m = xl_m.parse(m_sheet).ffill()
    with s2: d_sheet = st.selectbox("Select Mapping Sheet", xl_d.sheet_names); df_map = xl_d.parse(d_sheet).ffill()

    cm1, cm2 = st.columns(2)
    with cm1:
        m_id, m_sz, m_od = st.selectbox("Cable ID", df_m.columns, 0), st.selectbox("Cable Size", df_m.columns, 1), st.selectbox("Outer Dia", df_m.columns, 2)
        m_f, m_t = st.selectbox("Fed From", df_m.columns, 3), st.selectbox("Fed To", df_m.columns, 4)
    with cm2:
        d_tg, d_ids = st.selectbox("Bank Tag", df_map.columns, 1), st.selectbox("Cables List", df_map.columns, 0)
        d_ty, d_ly, d_di = st.selectbox("Duct Type", df_map.columns, 2), st.selectbox("Layers", df_map.columns, 3), st.selectbox("Duct Dia", df_map.columns, 4)

    if st.button("🚀 Process Final Engineering Analysis"):
        all_results_for_export = []
        
        for tag in df_map[d_tg].unique():
            row = df_map[df_map[d_tg] == tag].iloc[0]
            dtype = str(row[d_ty]).upper()
            ids = [c.strip() for c in str(row[d_ids]).split(',')]
            db = df_m[df_m[m_id].isin(ids)]
            
            ducts = []
            if "DIRECT" in dtype:
                for cid in ids:
                    m = db[db[m_id] == cid]
                    if not m.empty:
                        ducts.append({'ref': f"C{len(ducts)+1}", 'dia': float(m[m_od].iloc[0]), 'area_occ': 0,
                                      'cables': [{'id': cid, 'od': float(m[m_od].iloc[0]), 'size': m[m_sz].iloc[0], 'from': m[m_f].iloc[0], 'to': m[m_t].iloc[0]}]})
            else:
                d_dia = float(row[d_di])
                area_limit = get_area(d_dia) * (fill_limit / 100)
                cur_c, cur_a = [], 0
                for cid in ids:
                    m = db[db[m_id] == cid]
                    if m.empty: continue
                    od, sz, f, t = float(m[m_od].iloc[0]), str(m[m_sz].iloc[0]), str(m[m_f].iloc[0]), str(m[m_t].iloc[0])
                    if (cur_a + get_area(od)) <= area_limit:
                        cur_c.append({'id': cid, 'od': od, 'size': sz, 'from': f, 'to': t}); cur_a += get_area(od)
                    else:
                        ducts.append({'ref': f"D{len(ducts)+1}", 'cables': cur_c, 'area_occ': cur_a, 'dia': d_dia})
                        cur_c, cur_a = [{'id': cid, 'od': od, 'size': sz, 'from': f, 'to': t}], get_area(od)
                if cur_c: ducts.append({'ref': f"D{len(ducts)+1}", 'cables': cur_c, 'area_occ': cur_a, 'dia': d_dia})

            n_sp = math.ceil(len(ducts) * (spare_duct_pct/100))
            for s in range(n_sp):
                ducts.append({'ref': 'SPARE', 'cables': [], 'area_occ': 0, 'dia': float(row[d_di]) if "CONCRETE" in dtype else 50})
            
            lyr = int(pd.to_numeric(row[d_ly], errors='coerce')) or 1
            clm = math.ceil(len(ducts)/lyr)
            rows_rep = []
            for d in ducts:
                fill_pct = f"{(d['area_occ']/get_area(d['dia'])*100):.1f}%" if d['dia'] > 0 else "0%"
                if d['cables']:
                    for c in d['cables']: rows_rep.append({'Duct Ref': d['ref'], 'Cable ID': c['id'], 'Fed From': c['from'], 'Fed To': c['to'], 'Cable Size': c['size'], 'Cable OD': f"{c['od']}mm", 'Filling %': fill_pct})
                else: rows_rep.append({'Duct Ref': d['ref'], 'Cable ID': 'SPARE', 'Fed From': '-', 'Fed To': '-', 'Cable Size': '-', 'Cable OD': '-', 'Filling %': '0%'})

            report_df = pd.DataFrame(rows_rep)
            all_results_for_export.append({'df': report_df, 'tag': tag, 'dtype': dtype, 'size': f"{lyr}x{clm}"})

            st.header(f"System Reference: {tag}")
            tab1, tab2 = st.tabs(["📋 Engineering Data", "📐 Sectional Visual"])
            with tab1: display_merged_table(report_df, tag, f"{lyr}x{clm}", dtype)
            with tab2:
                fig, bw, bh = draw_professional_trench(ducts, lyr, encasement_cover, duct_spacing, dtype, tag)
                st.plotly_chart(fig, use_container_width=True, key=f"v_{tag}")
                st.info(f"📐 Final Rounded Dimensions: {int(bw)}mm Wide x {int(bh)}mm Deep")
        
        # --- GLOBAL EXPORT BUTTONS ---
        st.divider()
        st.subheader("📥 Extract Full Project Report")
        ex1, ex2 = st.columns(2)
        with ex1:
            st.download_button("Download All Banks (Excel - Professional Merged)", data=export_all_to_excel(all_results_for_export), file_name="DuctBank_Report.xlsx", mime="application/vnd.ms-excel")
        with ex2:
            st.download_button("Download All Banks (PDF - A3 Landscape)", data=export_all_to_pdf(all_results_for_export), file_name="DuctBank_Report_A3.pdf", mime="application/pdf")