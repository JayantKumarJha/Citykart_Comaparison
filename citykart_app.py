import streamlit as st
import pandas as pd
import numpy as np
import folium
from streamlit_folium import st_folium
import io
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

# ─────────────────────────────────────────────────────────────────────────────
# PAGE CONFIG
# ─────────────────────────────────────────────────────────────────────────────
st.set_page_config(
    page_title="CityKart — Manual Route Analyser",
    page_icon="📏",
    layout="wide",
    initial_sidebar_state="expanded"
)

# ─────────────────────────────────────────────────────────────────────────────
# CSS
# ─────────────────────────────────────────────────────────────────────────────
st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Syne:wght@400;600;700;800&family=DM+Sans:wght@300;400;500&display=swap');

html, body, [class*="css"] { font-family: 'DM Sans', sans-serif; }
h1, h2, h3 { font-family: 'Syne', sans-serif !important; font-weight: 700; }
.stApp { background: #F5F4F0; }

section[data-testid="stSidebar"] {
    background: #0D1B2A !important;
    border-right: 3px solid #2ECC71;
}
section[data-testid="stSidebar"] * { color: #E8E4D9 !important; }
section[data-testid="stSidebar"] .stFileUploader label,
section[data-testid="stSidebar"] .stSelectbox label,
section[data-testid="stSidebar"] .stNumberInput label {
    color: #7DFFB3 !important;
    font-family: 'Syne', sans-serif !important;
    font-size: 13px !important;
    font-weight: 600 !important;
    letter-spacing: 0.06em !important;
    text-transform: uppercase !important;
}

div[data-testid="metric-container"] {
    background: #FFFFFF;
    border: 1.5px solid #E0DDD5;
    border-left: 4px solid #2ECC71;
    border-radius: 8px;
    padding: 12px 16px;
}
div[data-testid="metric-container"] label {
    font-family: 'Syne', sans-serif !important;
    font-size: 11px !important;
    text-transform: uppercase !important;
    letter-spacing: 0.08em !important;
    color: #888 !important;
}
div[data-testid="metric-container"] [data-testid="stMetricValue"] {
    font-family: 'Syne', sans-serif !important;
    font-size: 24px !important;
    font-weight: 800 !important;
    color: #0D1B2A !important;
}

div[data-testid="stButton"] > button {
    background: #2ECC71 !important;
    color: #0D1B2A !important;
    font-family: 'Syne', sans-serif !important;
    font-weight: 700 !important;
    font-size: 15px !important;
    letter-spacing: 0.05em !important;
    border: none !important;
    border-radius: 6px !important;
    padding: 12px 28px !important;
    width: 100% !important;
}
div[data-testid="stButton"] > button:hover { background: #27AE60 !important; }
div[data-testid="stDownloadButton"] > button {
    background: #0D1B2A !important;
    color: white !important;
    font-family: 'Syne', sans-serif !important;
    font-weight: 700 !important;
    border: none !important;
    border-radius: 6px !important;
    width: 100% !important;
}

.section-header {
    font-family: 'Syne', sans-serif;
    font-size: 13px;
    font-weight: 700;
    letter-spacing: 0.1em;
    text-transform: uppercase;
    color: #2ECC71;
    border-bottom: 1px solid #E0DDD5;
    padding-bottom: 6px;
    margin: 20px 0 12px 0;
}
.route-card {
    background: white;
    border-radius: 8px;
    border: 1px solid #E0DDD5;
    border-left: 4px solid #2ECC71;
    padding: 14px 18px;
    margin-bottom: 10px;
}
.route-card-title {
    font-family: 'Syne', sans-serif;
    font-size: 15px;
    font-weight: 700;
    color: #0D1B2A;
    margin-bottom: 6px;
}
.route-card-meta { font-size: 13px; color: #555; line-height: 1.8; }
.route-card-seq  { font-size: 12px; color: #888; margin-top: 6px; word-break: break-word; }
.info-box {
    background: #F0FFF6;
    border: 1px solid #A8E6C1;
    border-radius: 8px;
    padding: 14px 18px;
    margin-bottom: 16px;
    font-size: 13px;
    color: #1A5C35;
}
.warn-box {
    background: #FFFBF0;
    border: 1px solid #F0D080;
    border-radius: 8px;
    padding: 14px 18px;
    margin-bottom: 16px;
    font-size: 13px;
    color: #7A5C00;
}
.page-title {
    font-family: 'Syne', sans-serif;
    font-size: 36px;
    font-weight: 800;
    color: #0D1B2A;
    letter-spacing: -0.02em;
    line-height: 1.1;
}
.page-subtitle { font-size: 15px; color: #888; margin-top: 4px; }
.depot-badge {
    display: inline-block;
    background: #2ECC71;
    color: #0D1B2A;
    font-family: 'Syne', sans-serif;
    font-size: 12px;
    font-weight: 700;
    padding: 4px 12px;
    border-radius: 20px;
    margin-top: 8px;
    letter-spacing: 0.05em;
}
.stDataFrame { border-radius: 8px; overflow: hidden; }
.stProgress > div > div { background-color: #2ECC71 !important; }

.unmatched-pill {
    display: inline-block;
    background: #FFF0F0;
    border: 1px solid #FFAAAA;
    color: #CC2222;
    font-size: 11px;
    padding: 2px 8px;
    border-radius: 12px;
    margin: 2px 2px;
}
</style>
""", unsafe_allow_html=True)

# ─────────────────────────────────────────────────────────────────────────────
# CONSTANTS
# ─────────────────────────────────────────────────────────────────────────────
DEPOT_NAME = "CityKart Depot (Gurugram)"
DEPOT_LAT  = 28.43494
DEPOT_LON  = 76.87850

PALETTE = [
    '#E6194B','#3CB44B','#4363D8','#F58231','#911EB4',
    '#42D4F4','#F032E6','#469990','#9A6324','#800000',
    '#808000','#000075','#FF5733','#006FA6','#A30059',
    '#7A4900','#1CE6FF','#B05B3B','#00998F','#5A0007',
]

def get_color(i):
    return PALETTE[i % len(PALETTE)]


# ─────────────────────────────────────────────────────────────────────────────
# HAVERSINE
# ─────────────────────────────────────────────────────────────────────────────
def haversine(lat1, lon1, lat2, lon2):
    lat1, lon1, lat2, lon2 = map(np.radians, [lat1, lon1, lat2, lon2])
    dlat = lat2 - lat1
    dlon = lon2 - lon1
    a = np.sin(dlat/2)**2 + np.cos(lat1)*np.cos(lat2)*np.sin(dlon/2)**2
    return 6371 * 2 * np.arcsin(np.sqrt(a))


def calc_route_distance(stops_latlon, depot_lat, depot_lon):
    if not stops_latlon:
        return 0.0
    d = haversine(depot_lat, depot_lon, stops_latlon[0][0], stops_latlon[0][1])
    for i in range(len(stops_latlon) - 1):
        d += haversine(stops_latlon[i][0], stops_latlon[i][1],
                       stops_latlon[i+1][0], stops_latlon[i+1][1])
    d += haversine(stops_latlon[-1][0], stops_latlon[-1][1], depot_lat, depot_lon)
    return d


# ─────────────────────────────────────────────────────────────────────────────
# ROBUST FILE LOADER  ← THE FIX IS HERE
# ─────────────────────────────────────────────────────────────────────────────
def load_df(uploaded_file):
    """Load Excel or CSV into a DataFrame, stripping all column-name whitespace."""
    name = uploaded_file.name.lower()
    if name.endswith('.csv'):
        df = pd.read_csv(uploaded_file, header=0)
    else:
        df = pd.read_excel(uploaded_file, header=0)
    # Strip whitespace from every column name
    df.columns = [str(c).strip() for c in df.columns]
    # Strip whitespace from every string cell
    df = df.applymap(lambda x: x.strip() if isinstance(x, str) else x)
    return df


def detect_col(columns, keywords):
    """
    Return the first column name (case-insensitive) whose lowered name
    contains any of the given keywords, else None.
    """
    for col in columns:
        cl = col.lower()
        if any(kw in cl for kw in keywords):
            return col
    return None


def load_route_file(uploaded_file):
    df = load_df(uploaded_file)

    store_col = detect_col(df.columns, ['store', 'name'])
    route_col = detect_col(df.columns, ['route', 'veh', 'truck', 'cluster'])

    # Fallback: positional
    if store_col is None:
        store_col = df.columns[0]
    if route_col is None:
        route_col = df.columns[1]

    out = df[[store_col, route_col]].copy()
    out.columns = ['store_name', 'route_name']
    out['store_name'] = out['store_name'].astype(str).str.strip()
    out['route_name'] = out['route_name'].astype(str).str.strip()
    out = out.dropna(subset=['store_name', 'route_name'])
    out = out[out['store_name'].str.len() > 0]
    return out


def load_location_file(uploaded_file):
    df = load_df(uploaded_file)

    name_col = detect_col(df.columns, ['store', 'name'])
    lon_col  = detect_col(df.columns, ['lon'])
    lat_col  = detect_col(df.columns, ['lat'])

    # Fallback: positional
    if name_col is None:
        name_col = df.columns[0]
    if lon_col is None:
        lon_col = df.columns[1]
    if lat_col is None:
        lat_col = df.columns[2]

    # Build a clean dataframe using positional selection to avoid rename clashes
    out = pd.DataFrame({
        'store_name': df[name_col].astype(str).str.strip(),
        'lon':        pd.to_numeric(df[lon_col], errors='coerce'),
        'lat':        pd.to_numeric(df[lat_col], errors='coerce'),
    })
    out = out.dropna(subset=['lon', 'lat'])
    return out


# ─────────────────────────────────────────────────────────────────────────────
# EXCEL EXPORT
# ─────────────────────────────────────────────────────────────────────────────
def build_excel(route_data, unmatched, total_dist, depot_lat, depot_lon):
    wb   = openpyxl.Workbook()
    NAVY = '0D1B2A'
    LITE = 'F0FFF6'
    thin = Side(style='thin', color='DDDDDD')
    bdr  = Border(left=thin, right=thin, top=thin, bottom=thin)

    def hdr(ws, row, col, val):
        c = ws.cell(row=row, column=col, value=val)
        c.font      = Font(name='Calibri', bold=True, size=10, color='FFFFFF')
        c.fill      = PatternFill('solid', start_color=NAVY)
        c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        c.border    = bdr

    def dat(ws, row, col, val, bg='FFFFFF', center=True, wrap=False):
        c = ws.cell(row=row, column=col, value=val)
        c.font      = Font(name='Calibri', size=9)
        c.fill      = PatternFill('solid', start_color=bg)
        c.alignment = Alignment(horizontal='center' if center else 'left',
                                 vertical='center', wrap_text=wrap)
        c.border    = bdr

    # ── Sheet 1: Route Summary
    ws1 = wb.active
    ws1.title = 'Route Summary'
    ws1.merge_cells('A1:F1')
    c = ws1['A1']
    c.value = (f'CityKart Manual Route Distance Analysis  |  '
               f'Total Routes: {len(route_data)}  |  '
               f'Total Distance: {total_dist:,.1f} km  |  '
               f'Depot: {DEPOT_NAME}')
    c.font      = Font(name='Calibri', bold=True, size=12, color='FFFFFF')
    c.fill      = PatternFill('solid', start_color=NAVY)
    c.alignment = Alignment(horizontal='center', vertical='center')
    ws1.row_dimensions[1].height = 28

    for ci, h in enumerate(['Route Name','Stops','Distance (km)',
                             'First Stop','Last Stop','Store Sequence'], 1):
        hdr(ws1, 2, ci, h)
    ws1.row_dimensions[2].height = 28
    for ci, w in enumerate([20, 8, 14, 28, 28, 100], 1):
        ws1.column_dimensions[openpyxl.utils.get_column_letter(ci)].width = w

    for ri, rd in enumerate(route_data):
        xrow = ri + 3
        bg   = LITE if ri % 2 == 0 else 'FFFFFF'
        seq  = (DEPOT_NAME + ' → ' +
                ' → '.join(s['store'] for s in rd['stops']) +
                ' → ' + DEPOT_NAME)
        for ci, val in enumerate([
            rd['route_name'],
            len(rd['stops']),
            round(rd['distance'], 2),
            rd['stops'][0]['store'] if rd['stops'] else '',
            rd['stops'][-1]['store'] if rd['stops'] else '',
            seq
        ], 1):
            dat(ws1, xrow, ci, val, bg=bg, center=(ci != 6), wrap=(ci == 6))
        ws1.row_dimensions[xrow].height = 20

    total_row = len(route_data) + 3
    ws1.merge_cells(f'A{total_row}:B{total_row}')
    c = ws1[f'A{total_row}']
    c.value = 'GRAND TOTAL'
    c.font  = Font(name='Calibri', bold=True, size=10, color='FFFFFF')
    c.fill  = PatternFill('solid', start_color=NAVY)
    c.alignment = Alignment(horizontal='center', vertical='center')
    c2 = ws1.cell(row=total_row, column=3, value=round(total_dist, 2))
    c2.font   = Font(name='Calibri', bold=True, size=10, color='FFFFFF')
    c2.fill   = PatternFill('solid', start_color=NAVY)
    c2.alignment = Alignment(horizontal='center', vertical='center')
    ws1.row_dimensions[total_row].height = 22

    # ── Sheet 2: Stop Details
    ws2 = wb.create_sheet('Stop Details')
    ws2.merge_cells('A1:H1')
    c = ws2['A1']
    c.value     = 'Stop-by-Stop Distance Breakdown (Depot → Stores → Depot)'
    c.font      = Font(name='Calibri', bold=True, size=12, color='FFFFFF')
    c.fill      = PatternFill('solid', start_color=NAVY)
    c.alignment = Alignment(horizontal='center', vertical='center')
    ws2.row_dimensions[1].height = 24
    for ci, h in enumerate(['Route','Stop','From','To','Leg Dist (km)',
                             'Cum Dist (km)','Latitude','Longitude'], 1):
        hdr(ws2, 2, ci, h)
    ws2.row_dimensions[2].height = 26
    for ci, w in enumerate([20,7,30,30,14,14,12,12], 1):
        ws2.column_dimensions[openpyxl.utils.get_column_letter(ci)].width = w

    xrow = 3
    for ri, rd in enumerate(route_data):
        bg = LITE if ri % 2 == 0 else 'FFFFFF'
        cum_d = 0.0
        all_pts = (
            [{'store': DEPOT_NAME, 'lat': depot_lat, 'lon': depot_lon}]
            + rd['stops']
            + [{'store': DEPOT_NAME, 'lat': depot_lat, 'lon': depot_lon}]
        )
        for leg in range(len(all_pts) - 1):
            frm = all_pts[leg]
            to  = all_pts[leg + 1]
            ld  = haversine(frm['lat'], frm['lon'], to['lat'], to['lon'])
            cum_d += ld
            stop_label = 'START' if leg == 0 else (
                'RETURN' if leg == len(all_pts) - 2 else str(leg)
            )
            for ci, val in enumerate([
                rd['route_name'], stop_label,
                frm['store'], to['store'],
                round(ld, 2), round(cum_d, 2),
                round(to['lat'], 6), round(to['lon'], 6)
            ], 1):
                dat(ws2, xrow, ci, val, bg=bg)
            ws2.row_dimensions[xrow].height = 18
            xrow += 1

    if unmatched:
        ws3 = wb.create_sheet('Unmatched Stores')
        ws3.merge_cells('A1:B1')
        c = ws3['A1']
        c.value     = f'Stores in route file with no matching coordinates ({len(unmatched)} total)'
        c.font      = Font(name='Calibri', bold=True, size=11, color='FFFFFF')
        c.fill      = PatternFill('solid', start_color='AA2200')
        c.alignment = Alignment(horizontal='center', vertical='center')
        ws3.row_dimensions[1].height = 22
        hdr(ws3, 2, 1, 'Store Name')
        hdr(ws3, 2, 2, 'Note')
        ws3.column_dimensions['A'].width = 40
        ws3.column_dimensions['B'].width = 40
        for ri, store in enumerate(unmatched, 3):
            dat(ws3, ri, 1, store, bg='FFF0F0', center=False)
            dat(ws3, ri, 2, 'No coordinates found in locations file', bg='FFF0F0', center=False)
            ws3.row_dimensions[ri].height = 18

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf


# ─────────────────────────────────────────────────────────────────────────────
# FOLIUM MAP
# ─────────────────────────────────────────────────────────────────────────────
def build_map(route_data, depot_lat, depot_lon, total_dist):
    m = folium.Map(location=[depot_lat, depot_lon], zoom_start=5,
                   tiles='CartoDB positron')

    folium.Marker(
        location=[depot_lat, depot_lon],
        popup=folium.Popup(
            f'<b>🏭 DEPOT</b><br>{DEPOT_NAME}<br>'
            f'Lat: {depot_lat:.5f}<br>Lon: {depot_lon:.5f}', max_width=220),
        icon=folium.Icon(color='green', icon='home', prefix='fa')
    ).add_to(m)

    for i, rd in enumerate(route_data):
        color = get_color(i)
        stops = rd['stops']
        dist  = rd['distance']

        if not stops:
            continue

        lats  = [s['lat'] for s in stops]
        lons  = [s['lon'] for s in stops]
        c_lat = np.mean(lats)
        c_lon = np.mean(lons)
        max_r = max(haversine(c_lat, c_lon, s['lat'], s['lon']) for s in stops)

        folium.Circle(
            location=[c_lat, c_lon],
            radius=max(max_r * 1000, 8000),
            color=color, fill=True, fill_opacity=0.07, weight=1.2,
            popup=folium.Popup(
                f'<b>{rd["route_name"]}</b><br>'
                f'Stops: {len(stops)}<br>'
                f'Distance: {dist:,.1f} km',
                max_width=200)
        ).add_to(m)

        full_path = (
            [(depot_lat, depot_lon)]
            + [(s['lat'], s['lon']) for s in stops]
            + [(depot_lat, depot_lon)]
        )
        folium.PolyLine(
            full_path, color=color, weight=2.5, opacity=0.9,
            tooltip=f'{rd["route_name"]} — {len(stops)} stops, {dist:,.0f} km'
        ).add_to(m)

        for k in range(len(full_path) - 1):
            mid_lat = (full_path[k][0] + full_path[k+1][0]) / 2
            mid_lon = (full_path[k][1] + full_path[k+1][1]) / 2
            folium.CircleMarker(
                location=[mid_lat, mid_lon], radius=2,
                color=color, fill=True, fill_opacity=0.5, weight=0
            ).add_to(m)

        for stop_num, s in enumerate(stops, 1):
            folium.CircleMarker(
                location=[s['lat'], s['lon']], radius=6,
                color='white', weight=1.5, fill=True,
                fill_color=color, fill_opacity=1.0,
                popup=folium.Popup(
                    f'<b>{rd["route_name"]} — Stop {stop_num}</b><br>{s["store"]}',
                    max_width=220),
                tooltip=s['store']
            ).add_to(m)

        folium.Marker(
            location=[c_lat, c_lon],
            icon=folium.DivIcon(
                html=(f'<div style="font-size:10px;font-weight:700;color:white;'
                      f'background:{color};border-radius:4px;padding:2px 5px;'
                      f'white-space:nowrap;box-shadow:0 1px 3px rgba(0,0,0,.4);">'
                      f'{rd["route_name"]}</div>'),
                icon_size=(80, 20), icon_anchor=(40, 10)
            )
        ).add_to(m)

    legend = (
        f'<div style="position:fixed;bottom:28px;left:28px;z-index:1000;'
        f'background:white;padding:12px 16px;border-radius:8px;'
        f'border:1px solid #ccc;font-family:sans-serif;font-size:12px;'
        f'box-shadow:0 2px 6px rgba(0,0,0,.2);">'
        f'<b>📏 Manual Route Analysis</b><br>'
        f'Routes: <b>{len(route_data)}</b><br>'
        f'Total km: <b>{total_dist:,.1f}</b><br>'
        f'Depot → Stores → Depot<br>'
        f'</div>'
    )
    m.get_root().html.add_child(folium.Element(legend))
    return m


# ─────────────────────────────────────────────────────────────────────────────
# SIDEBAR
# ─────────────────────────────────────────────────────────────────────────────
with st.sidebar:
    st.markdown("""
    <div style="padding:16px 0 8px 0;">
        <div style="font-family:'Syne',sans-serif;font-size:22px;font-weight:800;
                    color:#2ECC71;letter-spacing:-0.02em;">CITYKART</div>
        <div style="font-family:'DM Sans',sans-serif;font-size:11px;
                    color:#6B8FA8;letter-spacing:0.12em;text-transform:uppercase;">
            Manual Route Analyser</div>
    </div>
    <hr style="border-color:#1E3A52;margin:8px 0 16px 0;">
    """, unsafe_allow_html=True)

    st.markdown('<p class="section-header" style="color:#7DFFB3">📁 File 1 — Route Allocation</p>',
                unsafe_allow_html=True)
    route_file = st.file_uploader(
        "Route Allocation File",
        type=['xlsx','xls','csv'],
        help="Columns: Store Name | Route\nOne row per store."
    )

    st.markdown('<p class="section-header" style="color:#7DFFB3">📁 File 2 — Store Locations</p>',
                unsafe_allow_html=True)
    loc_file = st.file_uploader(
        "Store Locations File",
        type=['xlsx','xls','csv'],
        help="Columns: Store Name | Longitude | Latitude"
    )

    st.markdown('<hr style="border-color:#1E3A52;margin:16px 0;">', unsafe_allow_html=True)
    analyse_btn = st.button("📏  ANALYSE ROUTES")

    st.markdown("""
    <div style="margin-top:24px;font-size:11px;color:#4A6A82;line-height:1.8">
        <b style="color:#7DFFB3">Depot (hardcoded)</b><br>
        Gurugram, Haryana<br>
        Lat: 28.43494  Lon: 76.87850<br><br>
        <b style="color:#7DFFB3">Distance Method</b><br>
        Haversine (great-circle)<br>
        Depot → Stops → Depot per route
    </div>
    """, unsafe_allow_html=True)


# ─────────────────────────────────────────────────────────────────────────────
# MAIN PANEL
# ─────────────────────────────────────────────────────────────────────────────
st.markdown("""
<div style="padding:8px 0 20px 0;">
    <div class="page-title">Manual Route Analyser</div>
    <div class="page-subtitle">
        Upload your existing route plan and get total distances per route and overall
    </div>
    <div class="depot-badge">🏭 Depot: Gurugram (28.43494, 76.87850)</div>
</div>
""", unsafe_allow_html=True)

if not analyse_btn:
    c1, c2 = st.columns(2)
    with c1:
        st.markdown("""
        <div class="info-box">
            <b>📋 File 1 — Route Allocation</b><br>
            Two columns (any header names):<br>
            • <b>Column 1</b> — Store Name<br>
            • <b>Column 2</b> — Route Name / Number<br><br>
            Example:<br>
            <code>Store A &nbsp;| Route 1</code><br>
            <code>Store B &nbsp;| Route 1</code><br>
            <code>Store C &nbsp;| Route 2</code><br>
            Accepts Excel (.xlsx / .xls) or CSV.
        </div>""", unsafe_allow_html=True)
    with c2:
        st.markdown("""
        <div class="info-box">
            <b>📋 File 2 — Store Locations</b><br>
            Three columns (any header names):<br>
            • <b>Column 1</b> — Store Name<br>
            • <b>Column 2</b> — Longitude<br>
            • <b>Column 3</b> — Latitude<br><br>
            Store names must match File 1 exactly.<br>
            The depot is hardcoded — do not include it here.<br>
            Accepts Excel (.xlsx / .xls) or CSV.
        </div>""", unsafe_allow_html=True)
    st.info("⬅️  Upload both files in the sidebar, then click **ANALYSE ROUTES**.")
    st.stop()

# ─────────────────────────────────────────────────────────────────────────────
# LOAD & VALIDATE
# ─────────────────────────────────────────────────────────────────────────────
if not route_file or not loc_file:
    st.error("⚠️  Please upload both files before analysing.")
    st.stop()

try:
    df_routes = load_route_file(route_file)
except Exception as e:
    st.error(f"Error reading route allocation file: {e}")
    st.stop()

try:
    df_loc = load_location_file(loc_file)
except Exception as e:
    st.error(f"Error reading locations file: {e}")
    st.stop()

# ── Debug info (visible to help diagnose issues) ──────────────────────────────
with st.expander("🔍 File preview (click to expand / collapse)", expanded=False):
    col1, col2 = st.columns(2)
    with col1:
        st.caption("Route file — first 10 rows")
        st.dataframe(df_routes.head(10), use_container_width=True)
    with col2:
        st.caption("Location file — first 10 rows")
        st.dataframe(df_loc.head(10), use_container_width=True)

# ── Case-insensitive merge via a lowercase key ────────────────────────────────
df_routes['_key'] = df_routes['store_name'].str.lower().str.strip()
df_loc['_key']    = df_loc['store_name'].str.lower().str.strip()

df_merged = pd.merge(
    df_routes,
    df_loc[['_key', 'lon', 'lat']],
    on='_key',
    how='left'
).drop(columns=['_key'])

unmatched = df_merged[df_merged['lat'].isna()]['store_name'].tolist()
matched   = df_merged[df_merged['lat'].notna()].copy()

if unmatched:
    st.markdown(f"""
    <div class="warn-box">
        <b>⚠️  {len(unmatched)} store(s) not found in locations file — excluded from distance calculation:</b><br>
        {''.join(f'<span class="unmatched-pill">{s}</span>' for s in unmatched)}
    </div>
    """, unsafe_allow_html=True)

if matched.empty:
    st.error("No stores could be matched. Use the preview above to compare store names in both files.")
    st.stop()

# ─────────────────────────────────────────────────────────────────────────────
# CALCULATE DISTANCES
# ─────────────────────────────────────────────────────────────────────────────
route_groups = matched.groupby('route_name', sort=False)

route_data = []
for route_name, grp in route_groups:
    stops = [
        {'store': row['store_name'], 'lat': row['lat'], 'lon': row['lon']}
        for _, row in grp.iterrows()
    ]
    stop_latlon = [(s['lat'], s['lon']) for s in stops]
    dist = calc_route_distance(stop_latlon, DEPOT_LAT, DEPOT_LON)
    route_data.append({
        'route_name': route_name,
        'stops':      stops,
        'distance':   dist
    })

route_data.sort(key=lambda x: x['route_name'])
total_dist = sum(rd['distance'] for rd in route_data)

# ─────────────────────────────────────────────────────────────────────────────
# TOP METRICS
# ─────────────────────────────────────────────────────────────────────────────
st.success(f"✅  Analysis complete — **{len(route_data)} routes**, "
           f"**{matched['store_name'].nunique()} stores**, "
           f"**{total_dist:,.1f} km** total")

total_stops = sum(len(rd['stops']) for rd in route_data)
avg_dist    = total_dist / len(route_data) if route_data else 0
max_rd      = max(route_data, key=lambda x: x['distance'])
min_rd      = min(route_data, key=lambda x: x['distance'])

m1, m2, m3, m4, m5, m6 = st.columns(6)
m1.metric("Total Routes",     len(route_data))
m2.metric("Total Distance",   f"{total_dist:,.1f} km")
m3.metric("Stores Covered",   matched['store_name'].nunique())
m4.metric("Avg Dist / Route", f"{avg_dist:,.1f} km")
m5.metric("Longest Route",    f"{max_rd['distance']:,.1f} km",
          delta=max_rd['route_name'], delta_color="off")
m6.metric("Shortest Route",   f"{min_rd['distance']:,.1f} km",
          delta=min_rd['route_name'], delta_color="off")

st.markdown("---")

# ─────────────────────────────────────────────────────────────────────────────
# TABS
# ─────────────────────────────────────────────────────────────────────────────
tab1, tab2, tab3 = st.tabs(["🗺️  Route Map", "📋  Route Details", "📊  Summary Table"])

with tab1:
    st.markdown('<p class="section-header">Manual Route Map</p>', unsafe_allow_html=True)
    st.caption("Each colour = one route. Click any marker or circle for store details.")
    map_obj = build_map(route_data, DEPOT_LAT, DEPOT_LON, total_dist)
    st_folium(map_obj, width=None, height=620, returned_objects=[])

with tab2:
    st.markdown('<p class="section-header">Route-by-Route Breakdown</p>', unsafe_allow_html=True)

    for i, rd in enumerate(route_data):
        color = get_color(i)
        dist  = rd['distance']
        seq   = " → ".join(
            [DEPOT_NAME] + [s['store'] for s in rd['stops']] + [DEPOT_NAME]
        )
        st.markdown(f"""
        <div class="route-card" style="border-left-color:{color}">
            <div class="route-card-title">
                <span style="display:inline-block;width:12px;height:12px;
                       background:{color};border-radius:2px;margin-right:6px;
                       vertical-align:middle;"></span>
                {rd['route_name']} — {len(rd['stops'])} stops
            </div>
            <div class="route-card-meta">
                Distance: <b>{dist:,.2f} km</b> &nbsp;|&nbsp;
                First stop: <b>{rd['stops'][0]['store'] if rd['stops'] else '—'}</b> &nbsp;|&nbsp;
                Last stop: <b>{rd['stops'][-1]['store'] if rd['stops'] else '—'}</b>
            </div>
            <div class="route-card-seq">📍 {seq}</div>
        </div>
        """, unsafe_allow_html=True)

    st.markdown('<p class="section-header" style="margin-top:24px">Leg-by-Leg Detail</p>',
                unsafe_allow_html=True)
    rows = []
    for rd in route_data:
        cum_d = 0.0
        prev_lat, prev_lon, prev_name = DEPOT_LAT, DEPOT_LON, DEPOT_NAME
        for si, s in enumerate(rd['stops'], 1):
            leg    = haversine(prev_lat, prev_lon, s['lat'], s['lon'])
            cum_d += leg
            rows.append({
                'Route':         rd['route_name'],
                'Stop':          si,
                'From':          prev_name,
                'To':            s['store'],
                'Lat':           round(s['lat'], 5),
                'Lon':           round(s['lon'], 5),
                'Leg (km)':      round(leg, 2),
                'Cum Dist (km)': round(cum_d, 2),
            })
            prev_lat, prev_lon, prev_name = s['lat'], s['lon'], s['store']
        ret_leg = haversine(prev_lat, prev_lon, DEPOT_LAT, DEPOT_LON)
        cum_d  += ret_leg
        rows.append({
            'Route':         rd['route_name'],
            'Stop':          'RETURN',
            'From':          prev_name,
            'To':            DEPOT_NAME,
            'Lat':           round(DEPOT_LAT, 5),
            'Lon':           round(DEPOT_LON, 5),
            'Leg (km)':      round(ret_leg, 2),
            'Cum Dist (km)': round(cum_d, 2),
        })

    st.dataframe(pd.DataFrame(rows), use_container_width=True, hide_index=True)

with tab3:
    st.markdown('<p class="section-header">Route Summary Table</p>', unsafe_allow_html=True)

    summary_rows = []
    for rd in route_data:
        summary_rows.append({
            'Route Name':    rd['route_name'],
            'Stops':         len(rd['stops']),
            'Distance (km)': round(rd['distance'], 2),
            '% of Total':    f"{100*rd['distance']/total_dist:.1f}%" if total_dist > 0 else '0%',
            'First Stop':    rd['stops'][0]['store'] if rd['stops'] else '',
            'Last Stop':     rd['stops'][-1]['store'] if rd['stops'] else '',
        })
    df_sum = pd.DataFrame(summary_rows)
    st.dataframe(df_sum, use_container_width=True, hide_index=True)

    st.markdown('<p class="section-header" style="margin-top:20px">Grand Totals</p>',
                unsafe_allow_html=True)
    gc1, gc2, gc3, gc4 = st.columns(4)
    gc1.metric("Total Routes",       len(route_data))
    gc2.metric("Total Stores",       matched['store_name'].nunique())
    gc3.metric("Total Distance",     f"{total_dist:,.2f} km")
    gc4.metric("Avg Distance/Route", f"{avg_dist:,.2f} km")

    if unmatched:
        st.markdown(f"""
        <div class="warn-box" style="margin-top:16px">
            <b>⚠️  {len(unmatched)} store(s) excluded (no coordinates found):</b><br>
            {''.join(f'<span class="unmatched-pill">{s}</span>' for s in unmatched)}
        </div>""", unsafe_allow_html=True)

# ─────────────────────────────────────────────────────────────────────────────
# DOWNLOAD
# ─────────────────────────────────────────────────────────────────────────────
st.markdown("---")
st.markdown('<p class="section-header">📥 Download Report</p>', unsafe_allow_html=True)
excel_buf = build_excel(route_data, unmatched, total_dist, DEPOT_LAT, DEPOT_LON)
st.download_button(
    label="⬇️  Download Distance Report (Excel)",
    data=excel_buf,
    file_name="CityKart_Manual_Route_Analysis.xlsx",
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
)
