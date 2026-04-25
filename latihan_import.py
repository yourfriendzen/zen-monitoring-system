import streamlit as st
import pandas as pd
import os
import glob
import plotly.express as px
from datetime import datetime, timedelta

# --- 1. CONFIG (STYLING TETAP) ---
st.set_page_config(page_title="ZEN MONITORING SYSTEM", layout="wide")

st.markdown("""
    <style>
    @import url('https://fonts.googleapis.com/css2?family=JetBrains+Mono:wght@400;700&display=swap');
    .stApp { background: #020205; color: #e0e6ed; font-family: 'Inter', sans-serif; }
    .metric-box {
        background: rgba(255, 255, 255, 0.03);
        border-left: 4px solid #ff4b4b;
        padding: 15px;
        border-radius: 8px;
        text-align: center;
    }
    .metric-val { font-size: 1.8rem; font-weight: 800; color: white; margin: 0; }
    .metric-label { font-size: 0.65rem; color: #ff4b4b; font-family: 'JetBrains Mono'; text-transform: uppercase; }
    [data-testid="stHeader"], footer { display: none !important; }
    .main-title { font-family: 'JetBrains Mono'; font-weight: 800; color: #ff4b4b; margin-bottom: 0; }
    .section-tag { color: #00f2ff; font-family: 'JetBrains Mono'; font-weight: bold; font-size: 0.8rem; margin-bottom: 10px;}
    </style>
    """, unsafe_allow_html=True)

# --- 2. DATA ENGINE ---
def fetch_master_data():
    try:
        user = os.getlogin()
        path = f"C:/Users/{user}/Downloads/sca/*.xlsx"
        files = glob.glob(path)
        if not files: return None, None, "FILE_NOT_FOUND"
        files.sort(reverse=True) 
        latest = files[0]
        
        df_raw = pd.read_excel(latest, engine='openpyxl', header=None, nrows=10)
        h_idx = 0
        for i, row in df_raw.iterrows():
            if any("COURIER" in str(cell).upper() for cell in row):
                h_idx = i
                break
        
        df_report = pd.read_excel(latest, engine='openpyxl', skiprows=h_idx)
        df_karyawan = pd.read_excel('data_karyawan.csv.xlsx', sheet_name='1 AREA', engine='openpyxl')
        return df_report, df_karyawan, os.path.basename(latest)
    except Exception as e:
        return None, None, str(e)

df_report, df_karyawan, status_file = fetch_master_data()

if df_report is not None:
    c_courier = next((c for c in df_report.columns if 'COURIER' in str(c).upper()), 'Pickup Courier')
    c_status = next((c for c in df_report.columns if 'STATUS' in str(c).upper()), 'Pickup Status')
    c_time = next((c for c in df_report.columns if 'CREATED' in str(c).upper() or 'TIME' in str(c).upper()), 'Pickup Created Time')
    c_name = next((c for c in df_report.columns if 'NAME' in str(c).upper()), 'Pickup Name')
    lat_col = 'Pickup Status Latitude'
    lon_col = 'Pickup Status Longitude'

    # --- 3. HEADER & FILTERS ---
    st.markdown(f"<h1 class='main-title'>ZEN MONITORING <span style='color:white'>SYSTEM</span></h1>", unsafe_allow_html=True)
    
    f1, f2 = st.columns([1, 2])
    with f1:
        selected_area = st.selectbox("📍 SELECT AREA", df_karyawan['AREA'].unique())
    
    df_k_f = df_karyawan[df_karyawan['AREA'] == selected_area].copy()
    df_report[c_courier] = df_report[c_courier].astype(str).str.strip().str.upper()
    df_k_f['ID KURIR'] = df_k_f['ID KURIR'].astype(str).str.strip().str.upper()
    
    merged = pd.merge(df_report, df_k_f[['ID KURIR', 'NAMA ALL SHIFT']], left_on=c_courier, right_on='ID KURIR', how='inner')

    with f2:
        raw_status = merged[c_status].unique().tolist()
        status_options = ["ONGOING"] + [str(s) for s in raw_status if pd.notna(s)]
        selected_status = st.multiselect("📊 SELECT STATUS LOGS", status_options, default=["ONGOING"])

    if "ONGOING" in selected_status:
        other = [s for s in selected_status if s != "ONGOING"]
        ongoing = merged[merged[c_status].isna() | merged[c_status].astype(str).isin(other)].copy()
    else:
        ongoing = merged[merged[c_status].astype(str).isin(selected_status)].copy()
    
    st.write("---")

    # --- 4. METRICS ---
    m1, m2, m3 = st.columns(3)
    label_m = f"{selected_status[0]} TASK" if selected_status else "TOTAL TASK"
    m1.markdown(f"<div class='metric-box'><p class='metric-label'>{label_m}</p><p class='metric-val'>{len(ongoing)}</p></div>", unsafe_allow_html=True)
    m2.markdown(f"<div class='metric-box'><p class='metric-label'>PETUGAS AKTIF</p><p class='metric-val'>{ongoing['NAMA ALL SHIFT'].nunique()}</p></div>", unsafe_allow_html=True)
    eff = round(len(ongoing)/max(1,ongoing['NAMA ALL SHIFT'].nunique()), 1)
    m3.markdown(f"<div class='metric-box'><p class='metric-label'>EFFICIENCY</p><p class='metric-val'>{eff}</p></div>", unsafe_allow_html=True)

    # --- 5. ANALYTICS & MAP ---
    st.write("##")
    col_left, col_right = st.columns([1.2, 1.8]) 

    if 'm_lat' not in st.session_state: st.session_state.m_lat = -6.2
    if 'm_lon' not in st.session_state: st.session_state.m_lon = 106.8
    if 'm_zoom' not in st.session_state: st.session_state.m_zoom = 10

    with col_left:
        st.markdown("<p class='section-tag'>● LOAD_ANALYTICS</p>", unsafe_allow_html=True)
        if not ongoing.empty:
            chart_data = ongoing.groupby('NAMA ALL SHIFT').size().reset_index(name='TOTAL').sort_values('TOTAL', ascending=True)
            fig = px.bar(chart_data, x='TOTAL', y='NAMA ALL SHIFT', orientation='h', color='TOTAL', color_continuous_scale=['#1a1a1a', '#ff4b4b'], text='TOTAL')
            fig.update_traces(textposition='outside')
            fig.update_layout(paper_bgcolor='rgba(0,0,0,0)', plot_bgcolor='rgba(0,0,0,0)', font_color="white", height=450, margin=dict(l=0,r=40,t=0,b=0), showlegend=False)
            fig.update_coloraxes(showscale=False)
            st.plotly_chart(fig, use_container_width=True, config={'displayModeBar': False})

    with col_right:
        st.markdown("<p class='section-tag'>● GEOTRACKER_FOCUS_MAP</p>", unsafe_allow_html=True)
        map_df = ongoing.copy()
        map_df['lat_f'] = pd.to_numeric(map_df[lat_col], errors='coerce')
        map_df['lon_f'] = pd.to_numeric(map_df[lon_col], errors='coerce')
        map_clean = map_df.dropna(subset=['lat_f', 'lon_f'])
        
        if not map_clean.empty:
            # FIX: Gunakan custom_data agar info di peta tidak tertukar
            fig_map = px.scatter_mapbox(
                map_clean, lat="lat_f", lon="lon_f",
                hover_name="NAMA ALL SHIFT",
                custom_data=[c_name], # Mengunci info Task Name ke tiap titik
                color_discrete_sequence=["#ff4b4b"], 
                zoom=st.session_state.m_zoom, 
                height=450,
                center={"lat": float(st.session_state.m_lat), "lon": float(st.session_state.m_lon)}
            )
            fig_map.update_traces(hovertemplate="<b>%{hovertext}</b><br>Pickup Name: %{customdata[0]}")
            fig_map.update_layout(mapbox_style="carto-darkmatter", margin={"r":0,"t":0,"l":0,"b":0}, paper_bgcolor='rgba(0,0,0,0)')
            st.plotly_chart(fig_map, use_container_width=True)

    # --- 6. MISSION LOGS ---
    st.write("---")
    st.markdown("<p class='section-tag'>● MISSION_LOGS (CLICK ROW TO FOCUS)</p>", unsafe_allow_html=True)
    if not ongoing.empty:
        ongoing['S_TIME'] = pd.to_datetime(ongoing[c_time], errors='coerce').dt.strftime('%d %b %H:%M')
        ongoing['E_TIME'] = (pd.to_datetime(ongoing[c_time], errors='coerce') + timedelta(days=1)).dt.strftime('%d %b %H:%M')
        
        display_df = ongoing[['NAMA ALL SHIFT', c_name, 'S_TIME', 'E_TIME', lat_col, lon_col, c_status]].copy()
        display_df.columns = ['COURIER', 'TASK', 'START', 'END', 'LAT', 'LON', 'STATUS']
        
        event = st.dataframe(display_df, use_container_width=True, hide_index=True, on_select="rerun", selection_mode="multi-row")
        
        if event.selection.rows:
            row_idx = event.selection.rows[-1]
            try:
                st.session_state.m_lat = float(display_df.iloc[row_idx]['LAT'])
                st.session_state.m_lon = float(display_df.iloc[row_idx]['LON'])
                st.session_state.m_zoom = 15
                st.rerun()
            except: pass
    # --- 7. ADDITIONAL SUMMARY (BOTTOM) ---
    st.write("---")
    col_sum1, col_sum2 = st.columns([1, 1]) # Kita bagi dua kolom biar gak kosong banget bawahnya

    with col_sum1:
        st.markdown("<p class='section-tag'>● PERSONNEL_TASK_COUNT</p>", unsafe_allow_html=True)
        if not ongoing.empty:
            # Tabel ringkasan petugas
            sum_ptgs = ongoing.groupby('NAMA ALL SHIFT').size().reset_index(name='TOTAL_TASK')
            sum_ptgs = sum_ptgs.sort_values('TOTAL_TASK', ascending=False)
            
            st.dataframe(
                sum_ptgs, 
                use_container_width=True, 
                hide_index=True,
                column_config={
                    "NAMA ALL SHIFT": "NAMA PETUGAS",   
                    "TOTAL_TASK": st.column_config.NumberColumn("JUMLAH")
                }
            )

    with col_sum2:
        # Lo bisa tambahin info lain di sini, misal status summary
        st.markdown("<p class='section-tag'>● STATUS_DISTRIBUTION</p>", unsafe_allow_html=True)
        if not ongoing.empty:
            sum_stat = ongoing.groupby(c_status).size().reset_index(name='COUNT')
            st.dataframe(sum_stat, use_container_width=True, hide_index=True)

else:
    st.error("UPLINK_FAILED: File SCA tidak terdeteksi.")