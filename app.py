import streamlit as st
import pandas as pd
import numpy as np
import openpyxl
from pptx import Presentation
from pptx.util import Inches, Pt
import matplotlib.pyplot as plt
import io
import zipfile
import datetime
import re

# ==============================================================================
# KONFIGURASI HALAMAN & TEMA DARK MODE (SESUAI DESAIN MOCKUP)
# ==============================================================================
st.set_page_config(
    page_title="Cloud Report Automation",
    page_icon="☁️",
    layout="wide",
    initial_sidebar_state="collapsed"
)

st.markdown("""
<style>
    /* Background utama hitam pekat */
    .stApp {
        background-color: #05070A;
        color: #E2E8F0;
        font-family: 'Inter', -apple-system, BlinkMacSystemFont, sans-serif;
    }
    /* Header Banner Biru Gelap */
    .hero-banner {
        background: linear-gradient(135deg, #132A46 0%, #0D1E33 100%);
        border: 1px solid #1E3A5F;
        border-radius: 12px;
        padding: 24px;
        text-align: center;
        margin-bottom: 24px;
    }
    .hero-title {
        font-size: 24px;
        font-weight: 700;
        color: #FFFFFF;
        letter-spacing: 0.5px;
        margin: 8px 0 4px 0;
    }
    .hero-sub {
        font-size: 13px;
        color: #94A3B8;
    }
    /* Badge Status Online */
    .status-badge {
        background-color: #062819;
        color: #22C55E;
        border: 1px solid #14532D;
        padding: 4px 12px;
        border-radius: 999px;
        font-size: 12px;
        font-weight: 600;
        float: right;
    }
    /* Kartu Target RSSI (Hijau Gelap) & Unlock (Biru Gelap) */
    .card-rssi {
        background-color: #07170F;
        border: 1px solid #123824;
        border-radius: 12px;
        padding: 20px;
    }
    .card-unlock {
        background-color: #071120;
        border: 1px solid #132B4F;
        border-radius: 12px;
        padding: 20px;
    }
    .num-rssi {
        font-size: 36px;
        font-weight: 700;
        color: #22C55E;
        line-height: 1.1;
        margin: 8px 0;
    }
    .num-unlock {
        font-size: 36px;
        font-weight: 700;
        color: #3B82F6;
        line-height: 1.1;
        margin: 8px 0;
    }
    .card-label {
        font-size: 13px;
        color: #94A3B8;
    }
    /* Box Section Monitoring & Riwayat */
    .section-box {
        background-color: #0A0D12;
        border: 1px solid #1E293B;
        border-radius: 12px;
        padding: 18px;
        margin-top: 16px;
    }
    .pill-done {
        background-color: #062819;
        color: #22C55E;
        padding: 2px 10px;
        border-radius: 999px;
        font-size: 12px;
    }
    .pill-warn {
        background-color: #2C1507;
        color: #F97316;
        padding: 2px 10px;
        border-radius: 999px;
        font-size: 12px;
    }
    /* Styling Tab & Button */
    .stTabs [data-baseweb="tab-list"] {
        gap: 8px;
        background-color: #0A0D12;
        padding: 6px;
        border-radius: 10px;
        border: 1px solid #1E293B;
    }
    .stTabs [data-baseweb="tab"] {
        color: #94A3B8;
        border-radius: 8px;
    }
    .stTabs [aria-selected="true"] {
        background-color: #1E293B !important;
        color: #FFFFFF !important;
    }
</style>
""", unsafe_allow_html=True)

# ==============================================================================
# INISIALISASI SESSION STATE (MONITORING & RIWAYAT)
# ==============================================================================
if "history" not in st.session_state:
    st.session_state.history = [
        {"title": "RSSI – 200 Site", "status": "Berhasil", "type": "done", "time": "Siap digunakan"},
        {"title": "Unlock – 500 Site", "status": "Berhasil", "type": "done", "time": "Siap digunakan"},
    ]
if "rssi_progress" not in st.session_state:
    st.session_state.rssi_progress = 100
if "rssi_status" not in st.session_state:
    st.session_state.rssi_status = "Selesai"
if "unlock_progress" not in st.session_state:
    st.session_state.unlock_progress = 0
if "unlock_status" not in st.session_state:
    st.session_state.unlock_status = "Standby"

# ==============================================================================
# FUNGSI HELPER (CLEAN FILENAME & GRAFIK RSSI)
# ==============================================================================
def clean_filename(name: str) -> str:
    return re.sub(r'[\\/*?:"<>|]', "_", str(name).strip())

def render_combo_chart(dates, bar_vals, line_vals, title, bar_label, line_label, threshold=None, ymax=None):
    """Membuat chart combo (Bar + Line) persis seperti aturan RepairComboChartTypes di VBA."""
    fig, ax1 = plt.subplots(figsize=(6.5, 3.2), dpi=150)
    fig.patch.set_facecolor('white')
    ax1.set_facecolor('white')
    
    x = np.arange(len(dates))
    bars = ax1.bar(x, bar_vals, width=0.45, color='#3B82F6', label=bar_label, zorder=2)
    ax1.set_xticks(x)
    ax1.set_xticklabels(dates, fontsize=8)
    ax1.tick_params(axis='y', labelsize=8)
    ax1.grid(axis='y', linestyle='--', alpha=0.4, zorder=1)
    if ymax:
        ax1.set_ylim(0, ymax)

    if line_vals is not None:
        ax2 = ax1.twinx()
        ax2.plot(x, line_vals, color='#F97316', marker='o', linewidth=2, label=line_label, zorder=3)
        ax2.tick_params(axis='y', labelsize=8)
        lines1, labels1 = ax1.get_legend_handles_labels()
        lines2, labels2 = ax2.get_legend_handles_labels()
        ax1.legend(lines1 + lines2, labels1 + labels2, loc='upper center', bbox_to_anchor=(0.5, -0.15), ncol=2, fontsize=7, frameon=False)
    else:
        if threshold is not None:
            ax1.axhline(threshold, color='#EF4444', linestyle='-', linewidth=1.8, label=f'Threshold ({threshold} dBm)', zorder=3)
        ax1.legend(loc='upper center', bbox_to_anchor=(0.5, -0.15), ncol=2, fontsize=7, frameon=False)

    ax1.set_title(title, fontsize=10, fontweight='bold', pad=8)
    plt.tight_layout()
    buf = io.BytesIO()
    plt.savefig(buf, format='png', bbox_inches='tight')
    plt.close(fig)
    buf.seek(0)
    return buf

# ==============================================================================
# ENGINE 1: RSSI GENERATOR (MAKSIMAL 200 REPORT PPTX)
# ==============================================================================
def run_rssi_engine(df_sites, df_kpi, template_bytes, progress_bar, status_text):
    zip_buffer = io.BytesIO()
    logs = []
    ok_count, fail_count = 0, 0
    
    # Batasi maksimal 200 report sesuai target
    df_sites = df_sites.head(200)
    total = len(df_sites)
    
    # Normalisasi nama kolom KPI
    df_kpi.columns = [str(c).strip() for c in df_kpi.columns]
    
    with zipfile.ZipFile(zip_buffer, "w", zipfile.ZIP_DEFLATED) as zf:
        for idx, row in df_sites.iterrows():
            step = idx + 1
            progress_bar.progress(int((step / total) * 100))
            
            site_id = str(row.iloc[0]).strip() if pd.notna(row.iloc[0]) else ""
            site_name = str(row.iloc[2]).strip() if len(row) > 2 and pd.notna(row.iloc[2]) else ""
            region_name = str(row.iloc[3]).strip() if len(row) > 3 and pd.notna(row.iloc[3]) else ""
            rssi_name = str(row.iloc[5]).strip() if len(row) > 5 and pd.notna(row.iloc[5]) else ""
            report_date = pd.to_datetime(row.iloc[6], errors='coerce') if len(row) > 6 else pd.NaT

            status_text.markdown(f"⚙️ Memproses RSSI **{step}/{total}**: `{site_id} - {rssi_name}`")

            if not site_id or not rssi_name or pd.isna(report_date):
                fail_count += 1
                logs.append(f"[GAGAL] Baris {idx+2}: Data Site ID / RSSI Name / Tanggal tidak lengkap.")
                continue

            try:
                prs = Presentation(io.BytesIO(template_bytes))
                date_str = report_date.strftime("%d %B %Y")

                # 1. Update Tanggal pada Slide 1 dan Slide 3-10 (Logika V8_UpdateSlideDate)
                target_slides = [0] + list(range(2, min(10, len(prs.slides))))
                for s_idx in target_slides:
                    for shape in prs.slides[s_idx].shapes:
                        if shape.has_text_frame:
                            txt = shape.text_frame.text
                            if any(m in txt.lower() for m in ["january","february","march","april","may","june","july","august","september","october","november","december","2025","2026"]):
                                shape.text_frame.text = date_str

                # 2. Update Region pada Tabel Slide 3 (Logika UpdateSlide3_50)
                if len(prs.slides) >= 3 and region_name:
                    for shape in prs.slides[2].shapes:
                        if shape.has_table:
                            tbl = shape.table
                            if len(tbl.rows) >= 2 and "region" in tbl.cell(0, 0).text.strip().lower():
                                tbl.cell(1, 0).text = region_name

                # 3. Filter data KPI berdasarkan Site ID & 4 hari terakhir dari Report Date
                site_col = [c for c in df_kpi.columns if "site" in c.lower() and "id" in c.lower()]
                date_col = [c for c in df_kpi.columns if "date" in c.lower()]
                
                sub_kpi = df_kpi.copy()
                if site_col:
                    sub_kpi = sub_kpi[sub_kpi[site_col[0]].astype(str).str.contains(site_id, case=False, na=False)]
                if date_col:
                    sub_kpi["_dt"] = pd.to_datetime(sub_kpi[date_col[0]], errors='coerce')
                    sub_kpi = sub_kpi[sub_kpi["_dt"] <= report_date].sort_values("_dt", ascending=False)
                    last_4_dates = sorted(sub_kpi["_dt"].dropna().unique())[-4:]
                    sub_kpi = sub_kpi[sub_kpi["_dt"].isin(last_4_dates)]
                    date_labels = [pd.Timestamp(d).strftime("%d-%b") for d in last_4_dates]
                else:
                    date_labels = ["D-3", "D-2", "D-1", "D0"]

                # Jika ada data KPI, generate chart Slide 4 (UL RSSI) dengan dimensi exact VBA (7.97" x 5.99")
                if len(sub_kpi) > 0 and len(prs.slides) >= 4:
                    rssi_cols = [c for c in sub_kpi.columns if "rssi" in c.lower()]
                    if rssi_cols:
                        vals = pd.to_numeric(sub_kpi.groupby(date_col[0])[rssi_cols[0]].mean(), errors='coerce').fillna(-110).tolist()
                        chart_img = render_combo_chart(
                            date_labels[:len(vals)], vals, None,
                            title=f"UL RSSI - {site_id} ({site_name})",
                            bar_label="UL Interference (dBm)", line_label="", threshold=-105.0
                        )
                        slide4 = prs.slides[3]
                        sw = prs.slide_width
                        w_in, h_in = Inches(7.97), Inches(5.99)
                        left = (sw - w_in) / 2
                        slide4.shapes.add_picture(chart_img, left, Inches(1.04), width=w_in, height=h_in)

                # Simpan hasil PPTX ke dalam ZIP
                out_ppt = io.BytesIO()
                prs.save(out_ppt)
                out_ppt.seek(0)
                fname = clean_filename(rssi_name)
                if not fname.lower().endswith(".pptx"):
                    fname += ".pptx"
                zf.writestr(fname, out_ppt.read())

                ok_count += 1
                logs.append(f"[BERHASIL] Baris {idx+2}: {site_id} -> {fname}")
            except Exception as e:
                fail_count += 1
                logs.append(f"[GAGAL] Baris {idx+2} ({site_id}): {str(e)}")

        # Tambahkan file Log ke dalam ZIP
        log_header = f"=== LOG RSSI REPORT ({datetime.datetime.now()}) ===\nSukses: {ok_count} | Gagal: {fail_count}\n\n"
        zf.writestr("LOG_RSSI_PPT.txt", log_header + "\n".join(logs))

    zip_buffer.seek(0)
    return zip_buffer, ok_count, fail_count, logs

# ==============================================================================
# ENGINE 2: UNLOCK FORM GENERATOR (MAKSIMAL 500 REPORT EXCEL)
# ==============================================================================
def run_unlock_engine(df_unlock, template_bytes, patch_files_dict, progress_bar, status_text):
    zip_buffer = io.BytesIO()
    logs = []
    ok_count, fail_count = 0, 0
    
    # Batasi maksimal 500 report sesuai target
    df_unlock = df_unlock.head(500)
    total = len(df_unlock)

    with zipfile.ZipFile(zip_buffer, "w", zipfile.ZIP_DEFLATED) as zf:
        for idx, row in df_unlock.iterrows():
            step = idx + 1
            progress_bar.progress(int((step / total) * 100))

            site_id = str(row.iloc[0]).strip() if pd.notna(row.iloc[0]) else ""
            # Kolom J = index ke-9 (Unlock Name) sesuai Module1 Unlock
            unlock_name = str(row.iloc[9]).strip() if len(row) > 9 and pd.notna(row.iloc[9]) else ""

            status_text.markdown(f"⚙️ Memproses Unlock Form **{step}/{total}**: `{unlock_name or site_id}`")

            if not unlock_name:
                fail_count += 1
                logs.append(f"Baris {idx+2}: GAGAL (UNLOCK NAME di Kolom J Kosong)")
                continue

            try:
                wb = openpyxl.load_workbook(io.BytesIO(template_bytes))
                ws_id = wb["---"] if "---" in wb.sheetnames else wb.worksheets[0]

                # Paste data Kolom A:R (1 s/d 18) ke baris 2 sheet '---'
                for col_idx in range(min(18, len(row))):
                    val = row.iloc[col_idx]
                    ws_id.cell(row=2, column=col_idx + 1).value = None if pd.isna(val) else val

                # Cek dokumen Patch berdasarkan Site ID (pengganti folder D:\FATP)
                if "SSV_FTR" in wb.sheetnames and site_id:
                    ws_ssv = wb["SSV_FTR"]
                    matched_patch = [fn for fn in patch_files_dict.keys() if fn.lower().startswith(site_id.lower())]
                    if matched_patch:
                        ws_ssv["B2"].value = f"[PATCH ATTACHED]: {matched_patch[0]}"

                out_xlsx = io.BytesIO()
                wb.save(out_xlsx)
                out_xlsx.seek(0)

                fname = clean_filename(unlock_name) + ".xlsx"
                zf.writestr(fname, out_xlsx.read())

                ok_count += 1
                logs.append(f"Baris {idx+2}: SUKSES -> {fname}")
            except Exception as e:
                fail_count += 1
                logs.append(f"Baris {idx+2}: GAGAL -> {str(e)}")

        log_header = f"=== LOG PROSES GENERATE UNLOCK REPORT ({datetime.datetime.now()}) ===\nTotal Sukses: {ok_count}\nTotal Gagal : {fail_count}\n-----------------------------------\n"
        zf.writestr("Log_Proses.txt", log_header + "\n".join(logs))

    zip_buffer.seek(0)
    return zip_buffer, ok_count, fail_count, logs

# ==============================================================================
# TAMPILAN UTAMA WEBSITE (DASHBOARD)
# ==============================================================================
st.markdown("""
<div class="hero-banner">
    <div style="font-size: 28px;">☁️</div>
    <div class="hero-title">CLOUD REPORT AUTOMATION</div>
    <div class="hero-sub">RSSI (200 Reports) • Unlock Form (500 Reports) • Multi User Browser Access</div>
</div>
""", unsafe_allow_html=True)

st.markdown("""
<div style="margin-bottom: 12px;">
    <span style="font-size: 20px; font-weight: 700; color: #FFFFFF;">REPORT AUTOMATION</span>
    <span class="status-badge">● Online</span>
    <div style="font-size: 13px; color: #94A3B8; margin-top: 2px;">Dashboard utama</div>
</div>
""", unsafe_allow_html=True)

# Kartu Target Report (RSSI = 200, Unlock Form = 500)
col1, col2 = st.columns(2)
with col1:
    st.markdown("""
    <div class="card-rssi">
        <div style="color: #22C55E; font-size: 20px;">📡</div>
        <div style="font-weight: 600; font-size: 15px; color: #F8FAFC; margin-top: 6px;">RSSI</div>
        <div class="num-rssi">200</div>
        <div class="card-label">Target report maksimal / batch</div>
    </div>
    """, unsafe_allow_html=True)

with col2:
    st.markdown("""
    <div class="card-unlock">
        <div style="color: #3B82F6; font-size: 20px;">⊞</div>
        <div style="font-weight: 600; font-size: 15px; color: #F8FAFC; margin-top: 6px;">Unlock Form</div>
        <div class="num-unlock">500</div>
        <div class="card-label">Target report maksimal / batch</div>
    </div>
    """, unsafe_allow_html=True)

st.write("")

# ==============================================================================
# TAB WORKSPACE: RSSI ENGINE & UNLOCK ENGINE
# ==============================================================================
tab_rssi, tab_unlock = st.tabs(["📡 RSSI Engine (200 Reports PPTX)", "⊞ Unlock Engine (500 Reports Excel)"])

with tab_rssi:
    st.markdown("#### Generator Laporan PowerPoint RSSI (Maks. 200 Site)")
    c_up1, c_up2, c_up3 = st.columns(3)
    with c_up1:
        f_dash = st.file_uploader("1. Upload Dashboard.xlsb (Dari Koordinator)", type=["xlsb", "xlsx"], key="dash_up")
    with c_up2:
        f_sites_rssi = st.file_uploader("2. Upload Data Site RSSI (.xlsx / .xlsm)", type=["xlsx", "xlsm"], key="site_rssi_up")
    with c_up3:
        f_tpl_ppt = st.file_uploader("3. Template PPTX (Opsional jika sudah di server)", type=["pptx"], key="tpl_ppt_up")

    if st.button("🚀 Generate 200 Report RSSI", type="primary", use_container_width=True):
        if not f_dash or not f_sites_rssi:
            st.error("Harap upload file Dashboard.xlsb dan Data Site RSSI terlebih dahulu.")
        else:
            # Cek template dari upload atau dari file bawaan di repo
            tpl_bytes = None
            if f_tpl_ppt:
                tpl_bytes = f_tpl_ppt.read()
            else:
                try:
                    with open("template_rssi.pptx", "rb") as f:
                        tpl_bytes = f.read()
                except FileNotFoundError:
                    st.error("File template_rssi.pptx belum ada di server. Silakan upload pada kolom 3.")

            if tpl_bytes:
                prog = st.progress(0)
                stat = st.empty()
                try:
                    # Baca daftar site dari sheet 'RSSI' (atau sheet pertama)
                    xl_site = pd.ExcelFile(f_sites_rssi)
                    sheet_target = "RSSI" if "RSSI" in xl_site.sheet_names else xl_site.sheet_names[0]
                    df_sites = xl_site.parse(sheet_target)

                    # Baca data KPI dari Dashboard.xlsb
                    engine_type = "pyxlsb" if f_dash.name.lower().endswith(".xlsb") else "openpyxl"
                    xl_dash = pd.ExcelFile(f_dash, engine=engine_type)
                    # Ambil sheet data mentah (sheet pertama yang bukan dashboard grafik)
                    data_sheets = [s for s in xl_dash.sheet_names if "dash" not in s.lower() and "statistic" not in s.lower()]
                    kpi_sheet = data_sheets[0] if data_sheets else xl_dash.sheet_names[0]
                    df_kpi = xl_dash.parse(kpi_sheet)

                    zip_res, ok_c, fail_c, log_lines = run_rssi_engine(df_sites, df_kpi, tpl_bytes, prog, stat)
                    
                    st.session_state.rssi_progress = 100
                    st.session_state.rssi_status = "Selesai"
                    st.session_state.history.insert(0, {
                        "title": f"RSSI – {ok_c} Site",
                        "status": "Berhasil" if fail_c == 0 else "Sebagian gagal",
                        "type": "done" if fail_c == 0 else "warn",
                        "time": datetime.datetime.now().strftime("%H:%M")
                    })

                    st.success(f"Selesai! Berhasil: **{ok_c}** report | Gagal: **{fail_c}** report.")
                    st.download_button(
                        label=f"📥 Download Semua Hasil RSSI ({ok_c} PPTX).zip",
                        data=zip_res,
                        file_name=f"RSSI_Report_{datetime.date.today()}.zip",
                        mime="application/zip",
                        use_container_width=True
                    )
                except Exception as e:
                    st.error(f"Terjadi kesalahan saat membaca file: {e}")

with tab_unlock:
    st.markdown("#### Generator Laporan Unlock Form (Maks. 500 Site)")
    u_up1, u_up2, u_up3 = st.columns(3)
    with u_up1:
        f_data_uf = st.file_uploader("1. Upload Data UF (.xlsx / .xlsm)", type=["xlsx", "xlsm"], key="uf_data_up")
    with u_up2:
        f_tpl_uf = st.file_uploader("2. Template Unlock (.xlsx / .xlsm)", type=["xlsx", "xlsm"], key="uf_tpl_up")
    with u_up3:
        f_patches = st.file_uploader("3. Upload File Patch FATP (Bisa pilih banyak file)", type=["xlsx", "xlsm", "xls"], accept_multiple_files=True, key="uf_patch_up")

    if st.button("🚀 Generate Report Unlock Form", type="primary", use_container_width=True):
        if not f_data_uf:
            st.error("Harap upload file Data UF terlebih dahulu.")
        else:
            tpl_uf_bytes = None
            if f_tpl_uf:
                tpl_uf_bytes = f_tpl_uf.read()
            else:
                try:
                    with open("template_unlock.xlsx", "rb") as f:
                        tpl_uf_bytes = f.read()
                except FileNotFoundError:
                    st.error("File template_unlock.xlsx belum ada di server. Silakan upload pada kolom 2.")

            if tpl_uf_bytes:
                prog_u = st.progress(0)
                stat_u = st.empty()
                patch_dict = {pf.name: pf.read() for pf in f_patches} if f_patches else {}

                df_uf = pd.read_excel(f_data_uf, sheet_name=0)
                zip_uf, ok_u, fail_u, log_u = run_unlock_engine(df_uf, tpl_uf_bytes, patch_dict, prog_u, stat_u)

                st.session_state.unlock_progress = 100
                st.session_state.unlock_status = "Selesai"
                st.session_state.history.insert(0, {
                    "title": f"Unlock – {ok_u} Site",
                    "status": "Berhasil" if fail_u == 0 else "Sebagian gagal",
                    "type": "done" if fail_u == 0 else "warn",
                    "time": datetime.datetime.now().strftime("%H:%M")
                })

                st.success(f"Selesai! Berhasil: **{ok_u}** file | Gagal: **{fail_u}** baris.")
                st.download_button(
                    label=f"📥 Download Semua Hasil Unlock Form ({ok_u} File).zip",
                    data=zip_uf,
                    file_name=f"Unlock_Report_{datetime.date.today()}.zip",
                    mime="application/zip",
                    use_container_width=True
                )

# ==============================================================================
# MONITORING PEKERJAAN & RIWAYAT REPORT (SESUAI MOCKUP BAWAH)
# ==============================================================================
st.markdown(f"""
<div class="section-box">
    <div style="font-weight: 600; font-size: 16px; color: #FFFFFF; margin-bottom: 14px;">Monitoring pekerjaan</div>
    <div style="display: flex; justify-content: space-between; font-size: 13px; margin-bottom: 6px;">
        <span>RSSI – Job #001 (Target 200)</span>
        <span class="pill-done">{st.session_state.rssi_status}</span>
    </div>
    <div style="width: 100%; background-color: #1E293B; height: 6px; border-radius: 99px; margin-bottom: 16px;">
        <div style="width: {st.session_state.rssi_progress}%; background-color: #22C55E; height: 6px; border-radius: 99px;"></div>
    </div>
    <div style="display: flex; justify-content: space-between; font-size: 13px; margin-bottom: 6px;">
        <span>Unlock – Job #002 (Target 500)</span>
        <span class="pill-done">{st.session_state.unlock_status}</span>
    </div>
    <div style="width: 100%; background-color: #1E293B; height: 6px; border-radius: 99px;">
        <div style="width: {st.session_state.unlock_progress}%; background-color: #3B82F6; height: 6px; border-radius: 99px;"></div>
    </div>
</div>
""", unsafe_allow_html=True)

hist_html = ""
for item in st.session_state.history[:5]:
    pill_cls = "pill-done" if item["type"] == "done" else "pill-warn"
    hist_html += f"""
    <div style="display: flex; justify-content: space-between; align-items: center; padding: 10px 0; border-bottom: 1px solid #1E293B; font-size: 14px;">
        <span>{item['title']} <span style="color:#64748B; font-size:12px;">({item['time']})</span></span>
        <span class="{pill_cls}">{item['status']}</span>
    </div>
    """

st.markdown(f"""
<div class="section-box">
    <div style="display: flex; justify-content: space-between; align-items: center; margin-bottom: 8px;">
        <span style="font-weight: 600; font-size: 16px; color: #FFFFFF;">Riwayat report</span>
        <span style="font-size: 12px; color: #94A3B8;">Lihat semua</span>
    </div>
    {hist_html}
</div>
""", unsafe_allow_html=True)
