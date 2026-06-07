import streamlit as st
import pandas as pd
from io import BytesIO
from geopy.distance import geodesic

# --- STREAMLIT CONFIG ---
st.set_page_config(page_title="ZEN MONITORING SYSTEM (Online)", layout="wide")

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

st.title("ZEN MONITORING SYSTEM - Online")
st.write("Upload file laporan dan data karyawan dari HP, lalu proses langsung di browser. Backup asli tetap di `latihan_import.py`.")


@st.cache_data(persist="disk")
def get_target_coords(address):
    import re
    from geopy.geocoders import Nominatim, Photon

    def normalize(addr):
        addr = str(addr).replace('\n', ' ').replace('\r', ' ').strip()
        addr = re.sub(r'\s+', ' ', addr)
        addr = re.sub(r'\s*,\s*', ', ', addr)
        addr = re.sub(r'\bJl\.?\b', 'Jalan', addr, flags=re.IGNORECASE)
        addr = re.sub(r'\bJln\b', 'Jalan', addr, flags=re.IGNORECASE)
        addr = re.sub(r'\bGg\.?\b', 'Gang', addr, flags=re.IGNORECASE)
        addr = re.sub(r'\bKEC\.?\b[: ]*', 'Kec. ', addr, flags=re.IGNORECASE)
        addr = re.sub(r'\bKEL\.?\b[: ]*', 'Kel. ', addr, flags=re.IGNORECASE)
        addr = re.sub(r'\bKOTA\b[: ]*', '', addr, flags=re.IGNORECASE)
        addr = re.sub(r'\bDKI\b\s*JAKARTA', 'Jakarta', addr, flags=re.IGNORECASE)
        addr = re.sub(r'\s{2,}', ' ', addr)
        addr = addr.strip(' ,')
        addr = re.sub(r'Jalan\.', 'Jalan', addr)
        return addr

    def remove_parentheses(addr):
        return re.sub(r'\(.*?\)', '', addr).strip(' ,')

    def strip_prefix(addr):
        markers = [r'\bJalan\b', r'\bJl\b', r'\bRuko\b', r'\bGedung\b', r'\bTower\b', r'\bKomplek\b', r'\bCluster\b', r'\bPerumahan\b', r'\bBlok\b', r'\bGang\b']
        for marker in markers:
            m = re.search(marker, addr, flags=re.IGNORECASE)
            if m:
                return addr[m.start():].strip(' ,')
        return addr

    def maybe_city(addr):
        lower = addr.lower()
        if any(city in lower for city in ['jakarta', 'tangerang', 'bekasi', 'bogor', 'depok', 'bandung', 'surabaya', 'semarang']):
            return addr
        return f"{addr}, Jakarta, Indonesia"

    address = normalize(address)
    if not address or address.lower() in {'nan', 'none', 'null', 'nan.0', ''}:
        return None

    candidates = []
    def add_candidate(q):
        q = str(q).strip(' ,')
        if q and q not in candidates:
            candidates.append(q)

    add_candidate(address)
    add_candidate(remove_parentheses(address))
    add_candidate(strip_prefix(address))
    add_candidate(maybe_city(strip_prefix(address)))
    add_candidate(maybe_city(remove_parentheses(address)))
    add_candidate(f"{address}, Indonesia")
    add_candidate(f"{strip_prefix(address)}, Indonesia")

    for query in candidates:
        try:
            photon = Photon(timeout=10)
            location = photon.geocode(query, exactly_one=True)
            if location:
                return {'lat': location.latitude, 'lon': location.longitude, 'query': query, 'source': 'photon'}
        except Exception:
            pass

    for query in candidates:
        try:
            geolocator = Nominatim(user_agent="zen_monitor_online", timeout=10)
            location = geolocator.geocode(query, exactly_one=True, language='id', country_codes='id')
            if location:
                return {'lat': location.latitude, 'lon': location.longitude, 'query': query, 'source': 'nominatim'}
        except Exception:
            pass

    return None


def is_valid_coordinate(lat, lon):
    try:
        lat = float(lat)
        lon = float(lon)
    except Exception:
        return False
    return pd.notna(lat) and pd.notna(lon) and -90 <= lat <= 90 and -180 <= lon <= 180


def load_uploaded_file(uploaded_file):
    if uploaded_file is None:
        return None
    uploaded_file.seek(0)
    if uploaded_file.name.lower().endswith('.csv'):
        return pd.read_csv(uploaded_file)
    return pd.read_excel(uploaded_file, engine='openpyxl')


def parse_upload_with_header_detection(uploaded_file):
    uploaded_file.seek(0)
    if uploaded_file.name.lower().endswith('.csv'):
        return pd.read_csv(uploaded_file)
    raw = pd.read_excel(uploaded_file, engine='openpyxl', header=None, nrows=12)
    h_idx = 0
    for i, row in raw.iterrows():
        if any("COURIER" in str(cell).upper() for cell in row):
            h_idx = i
            break
    uploaded_file.seek(0)
    return pd.read_excel(uploaded_file, engine='openpyxl', header=h_idx)


def parse_manual_upload(uploaded_file):
    if uploaded_file.name.lower().endswith('.csv'):
        df = pd.read_csv(uploaded_file)
    else:
        df = pd.read_excel(uploaded_file, engine='openpyxl')
    columns = {c.strip().lower(): c for c in df.columns}
    rename_map = {}
    for key, proper in {
        'pickup address': 'Pickup Address',
        'nama all shift': 'NAMA ALL SHIFT',
        'area': 'AREA',
        'manual latitude': 'Manual Latitude',
        'manual longitude': 'Manual Longitude',
        'notes': 'Notes'
    }.items():
        if key in columns:
            rename_map[columns[key]] = proper
    df = df.rename(columns=rename_map)
    for col in ['Pickup Address', 'NAMA ALL SHIFT', 'AREA', 'Manual Latitude', 'Manual Longitude', 'Notes']:
        if col not in df.columns:
            df[col] = ''
    return df[['Pickup Address', 'NAMA ALL SHIFT', 'AREA', 'Manual Latitude', 'Manual Longitude', 'Notes']]


def normalize_key_columns(df):
    df = df.copy()
    df['addr_key'] = df['Pickup Address'].astype(str).str.strip().str.lower()
    df['name_key'] = df['NAMA ALL SHIFT'].astype(str).str.strip().str.upper()
    df['area_key'] = df['AREA'].astype(str).str.strip().str.upper()
    return df


def merge_manual_geotag_store(existing, uploaded):
    uploaded = uploaded.copy()
    for col in ['Pickup Address', 'NAMA ALL SHIFT', 'AREA', 'Manual Latitude', 'Manual Longitude', 'Notes']:
        if col not in uploaded.columns:
            uploaded[col] = ''
    uploaded = normalize_key_columns(uploaded)
    existing = normalize_key_columns(existing)
    combined = pd.concat([existing, uploaded], ignore_index=True)
    combined = combined.groupby(['addr_key'], as_index=False).agg({
        'Pickup Address': 'first',
        'NAMA ALL SHIFT': 'first',
        'AREA': 'first',
        'Manual Latitude': lambda x: [v for v in x if str(v).strip()][-1] if any(str(v).strip() for v in x) else '',
        'Manual Longitude': lambda x: [v for v in x if str(v).strip()][-1] if any(str(v).strip() for v in x) else '',
        'Notes': lambda x: [v for v in x if str(v).strip()][-1] if any(str(v).strip() for v in x) else '',
    })
    return normalize_key_columns(combined)


def prepare_geotag_data(df, use_progress=False):
    df = df.copy()
    target_coords_list = []
    radius_list = []
    petugas_coords_list = []
    geotag_query_list = []
    geocoder_source_list = []

    progress = None
    total_rows = len(df)
    if use_progress and total_rows > 0:
        progress = st.progress(0, text="Mengambil koordinat geotag...")

    for idx, (_, row) in enumerate(df.iterrows()):
        if progress is not None:
            progress.progress((idx + 1) / total_rows, text=f"Mengambil koordinat geotag... ({idx + 1}/{total_rows})")

        p_lat = pd.to_numeric(row.get('Pickup Status Latitude', row.get('Pickup Latitude', row.get('Latitude', None))), errors='coerce')
        p_lon = pd.to_numeric(row.get('Pickup Status Longitude', row.get('Pickup Longitude', row.get('Longitude', None))), errors='coerce')
        address = str(row.get('Pickup Address', ''))

        petugas_coords_list.append(f"{p_lat if pd.notna(p_lat) else '-'}, {p_lon if pd.notna(p_lon) else '-'}")

        manual_lat = pd.to_numeric(row.get('Manual Latitude'), errors='coerce')
        manual_lon = pd.to_numeric(row.get('Manual Longitude'), errors='coerce')
        if is_valid_coordinate(manual_lat, manual_lon):
            t_lat = manual_lat
            t_lon = manual_lon
            target_coords_list.append(f"{float(t_lat)}, {float(t_lon)}")
            geotag_query_list.append('manual')
            geocoder_source_list.append('manual')
        else:
            target = get_target_coords(address)
            if target:
                t_lat = pd.to_numeric(target.get('lat'), errors='coerce')
                t_lon = pd.to_numeric(target.get('lon'), errors='coerce')
                target_coords_list.append(f"{t_lat if pd.notna(t_lat) else 'Invalid'}, {t_lon if pd.notna(t_lon) else 'Invalid'}")
                geotag_query_list.append(target.get('query', ''))
                geocoder_source_list.append(target.get('source', ''))
            else:
                t_lat = None
                t_lon = None
                target_coords_list.append("Not Found")
                geotag_query_list.append("")
                geocoder_source_list.append("")

        if is_valid_coordinate(t_lat, t_lon) and is_valid_coordinate(p_lat, p_lon):
            dist = geodesic((float(t_lat), float(t_lon)), (float(p_lat), float(p_lon))).meters
            radius_list.append(f"{int(dist)}m")
        else:
            radius_list.append("-")

    df['GEOTAG_PETUGAS'] = petugas_coords_list
    df['GEOTAG_ADDRESS'] = target_coords_list
    df['GEOTAG_QUERY'] = geotag_query_list
    df['GEOCODER_SOURCE'] = geocoder_source_list
    df['RADIUS'] = radius_list
    if progress is not None:
        progress.empty()
    return df


def find_column_like(df, preferred_list, keywords=['LAT', 'LON', 'LONG', 'LONGITUDE']):
    for p in preferred_list:
        if p in df.columns:
            return p
    for kw in keywords:
        for c in df.columns:
            if kw in str(c).upper():
                return c
    return None


with st.sidebar.expander("Upload data sumber", expanded=True):
    st.write("Upload file laporan, data karyawan, dan file manual geotag jika sudah tersedia.")
    uploaded_report = st.file_uploader("Upload SCA report file (.xlsx / .csv)", type=['xlsx', 'csv'], key='upload_report')
    uploaded_karyawan = st.file_uploader("Upload karyawan file (.xlsx / .csv)", type=['xlsx', 'csv'], key='upload_karyawan')
    uploaded_manual = st.file_uploader("Upload manual geotag file (.xlsx / .csv) - optional", type=['xlsx', 'csv'], key='upload_manual')

if uploaded_report is None or uploaded_karyawan is None:
    st.warning("Silakan upload kedua file: laporan SCA dan data karyawan agar aplikasi dapat berjalan.")
    if uploaded_report is None:
        st.info("Upload file laporan SCA terlebih dahulu.")
    if uploaded_karyawan is None:
        st.info("Upload file data karyawan terlebih dahulu.")
    st.stop()

try:
    df_report = parse_upload_with_header_detection(uploaded_report)
except Exception as e:
    st.error(f"Gagal membaca file laporan: {e}")
    st.stop()

try:
    uploaded_karyawan.seek(0)
    if uploaded_karyawan.name.lower().endswith('.csv'):
        df_karyawan = pd.read_csv(uploaded_karyawan)
    else:
        try:
            df_karyawan = pd.read_excel(uploaded_karyawan, sheet_name='1 AREA', engine='openpyxl')
        except Exception:
            uploaded_karyawan.seek(0)
            df_karyawan = pd.read_excel(uploaded_karyawan, engine='openpyxl')
except Exception as e:
    st.error(f"Gagal membaca file data karyawan: {e}")
    st.stop()

manual_store = pd.DataFrame(columns=['Pickup Address', 'NAMA ALL SHIFT', 'AREA', 'Manual Latitude', 'Manual Longitude', 'Notes'])
if uploaded_manual is not None:
    try:
        manual_store = parse_manual_upload(uploaded_manual)
        st.success(f"Manual geotag file terload: {len(manual_store)} baris.")
    except Exception as e:
        st.error(f"Gagal membaca manual geotag file: {e}")
        st.stop()

c_courier = next((c for c in df_report.columns if 'COURIER' in str(c).upper()), None)
if c_courier is None and 'Pickup Courier' in df_report.columns:
    c_courier = 'Pickup Courier'

c_status = next((c for c in df_report.columns if 'STATUS' in str(c).upper()), 'Pickup Status')
c_name = next((c for c in df_report.columns if 'NAME' in str(c).upper()), 'Pickup Name')

if c_courier is None:
    st.error(f"COURIER column tidak ditemukan. Kolom tersedia: {', '.join(map(str, df_report.columns))}")
    st.stop()

lat_col = find_column_like(df_report, ['Pickup Status Latitude', 'Pickup Latitude', 'Latitude', 'Lat'])
lon_col = find_column_like(df_report, ['Pickup Status Longitude', 'Pickup Longitude', 'Longitude', 'Lon'])

if lat_col is None or lon_col is None:
    st.warning(f"Kolom koordinat tidak ditemukan. Kolom tersedia: {', '.join(map(str, df_report.columns))}")


# Merge report dengan data karyawan

df_report[c_courier] = df_report[c_courier].astype(str).str.strip().str.upper()
df_karyawan['ID KURIR'] = df_karyawan.get('ID KURIR', df_karyawan.columns[0]).astype(str).str.strip().str.upper()
if 'NAMA ALL SHIFT' not in df_karyawan.columns:
    df_karyawan['NAMA ALL SHIFT'] = df_karyawan.iloc[:, 1].astype(str).str.strip().str.upper() if df_karyawan.shape[1] > 1 else ''

merged = pd.merge(df_report, df_karyawan[['ID KURIR', 'NAMA ALL SHIFT']], left_on=c_courier, right_on='ID KURIR', how='inner')
merged['AREA'] = merged.get('AREA', '')

if not manual_store.empty:
    manual_store = normalize_key_columns(manual_store)
    merged['addr_key'] = merged['Pickup Address'].astype(str).str.strip().str.lower()
    merged = pd.merge(
        merged,
        manual_store[['addr_key', 'Manual Latitude', 'Manual Longitude']].drop_duplicates(subset=['addr_key']),
        on=['addr_key'], how='left'
    )
    merged.drop(columns=['addr_key'], inplace=True, errors='ignore')
else:
    merged['Manual Latitude'] = ''
    merged['Manual Longitude'] = ''

with st.expander("Manual Geotag Tools", expanded=True):
    st.write("Download template, isi Manual Latitude / Manual Longitude dan upload kembali. Data manual tidak disimpan ke laptop secara otomatis di versi online ini.")
    template_df = merged[['Pickup Address', c_name, 'NAMA ALL SHIFT', 'AREA']].drop_duplicates().copy()
    template_df['Manual Latitude'] = ''
    template_df['Manual Longitude'] = ''
    template_df['Notes'] = ''
    if not manual_store.empty:
        template_df['addr_key'] = template_df['Pickup Address'].astype(str).str.strip().str.lower()
        manual_store_clean = manual_store[['addr_key', 'Manual Latitude', 'Manual Longitude', 'Notes']].copy()
        template_df = pd.merge(template_df, manual_store_clean, on='addr_key', how='left', suffixes=('', '_stored'))
        template_df['Manual Latitude'] = template_df['Manual Latitude_stored'].fillna(template_df['Manual Latitude'])
        template_df['Manual Longitude'] = template_df['Manual Longitude_stored'].fillna(template_df['Manual Longitude'])
        template_df['Notes'] = template_df['Notes_stored'].fillna(template_df['Notes'])
        template_df = template_df.drop(columns=['addr_key', 'Manual Latitude_stored', 'Manual Longitude_stored', 'Notes_stored'], errors='ignore')

    buffer = BytesIO()
    template_df.to_excel(buffer, index=False, engine='openpyxl')
    buffer.seek(0)
    st.download_button(
        "Download Manual Geotag Template",
        data=buffer,
        file_name="manual_geotag_template_online.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )

if merged.empty:
    st.warning("Hasil merge kosong. Periksa kembali kolom COURIER dan data karyawan.")
    st.stop()

if 'focus_courier' not in st.session_state:
    st.session_state.focus_courier = None
if 'focus_selector_main' not in st.session_state:
    st.session_state.focus_selector_main = "--"


def reset_focus():
    st.session_state.focus_courier = None
    st.session_state.focus_selector_main = "--"

f1, f2 = st.columns([1, 2])
with f1:
    selected_area = st.selectbox("📍 SELECT AREA", merged['AREA'].fillna('').astype(str).unique())

merged['AREA'] = merged['AREA'].astype(str)
selected_area = selected_area or ''
merged = merged[merged['AREA'] == selected_area].copy() if selected_area else merged.copy()

with f2:
    raw_status = merged[c_status].unique().tolist()
    status_options = ["ONGOING"] + [str(s) for s in raw_status if pd.notna(s) and str(s).strip()]
    if not status_options:
        status_options = ["ONGOING"]
    default_status = ["ONGOING"] if "ONGOING" in status_options else status_options
    selected_status = st.multiselect("📊 SELECT STATUS LOGS", status_options, default=default_status)

if "ONGOING" in selected_status:
    other = [s for s in selected_status if s != "ONGOING"]
    status_filtered = merged[merged[c_status].isna() | merged[c_status].astype(str).isin(other)].copy()
else:
    status_filtered = merged[merged[c_status].astype(str).isin(selected_status)].copy()

summary_df = status_filtered.groupby('NAMA ALL SHIFT').size().reset_index(name='TOTAL_TASK').sort_values('TOTAL_TASK', ascending=False)

if not summary_df.empty:
    st.markdown("### FOKUS TASK PETUGAS")
    focus_options = ["--"] + summary_df['NAMA ALL SHIFT'].tolist()
    st.write("Pilih petugas untuk fokus mission logs dan map. Kontrol ini tersedia langsung di halaman utama.")
    selected_focus_main = st.selectbox("📍 Fokus Petugas", focus_options, key="focus_selector_main")
    if selected_focus_main != "--":
        st.session_state.focus_courier = selected_focus_main
    elif st.session_state.focus_courier is not None and selected_focus_main == "--":
        st.session_state.focus_courier = None

    col1, col2 = st.columns([3, 1])
    with col1:
        st.write("Tidak perlu sidebar. Pilih nama petugas di sini, lalu tekan Reset Fokus jika ingin kembali semua.")
    with col2:
        if st.button("Reset Fokus", key="reset_focus", on_click=reset_focus):
            pass
        if st.session_state.focus_courier:
            st.info(f"Fokus: {st.session_state.focus_courier}")

if st.session_state.focus_courier:
    ongoing = status_filtered[status_filtered['NAMA ALL SHIFT'] == st.session_state.focus_courier].copy()
else:
    ongoing = status_filtered.copy()

if not ongoing.empty:
    ongoing = prepare_geotag_data(ongoing, use_progress=True)
else:
    ongoing['GEOTAG_PETUGAS'] = []
    ongoing['GEOTAG_ADDRESS'] = []
    ongoing['GEOTAG_QUERY'] = []
    ongoing['GEOCODER_SOURCE'] = []
    ongoing['RADIUS'] = []

st.markdown("### Hasil Geotag dan Radius")
st.dataframe(ongoing.head(50))

output_buffer = BytesIO()
ongoing.to_excel(output_buffer, index=False, engine='openpyxl')
output_buffer.seek(0)
st.download_button(
    "Download hasil geotag sebagai Excel",
    data=output_buffer,
    file_name="hasil_geotag_online.xlsx",
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
)
