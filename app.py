import streamlit as st
import qrcode
from docxtpl import DocxTemplate, InlineImage
from docx.shared import Inches
from io import BytesIO
import zipfile
import datetime
import json
import os

st.set_page_config(page_title="A5 Permit Generator - Trail & Error", layout="wide")

# ==================== PROFESSIONAL UI & STYLING ====================
st.markdown("""
    <style>
    .stApp {
        background: linear-gradient(135deg, #0f172a 0%, #1e293b 50%, #0f172a 100%);
        color: #f8fafc;
    }
    /* Labels in bright cyan-blue against dark background */
    .stTextInput label, .stSelectbox label, .stMultiSelect label, .stCheckbox label, .stDateInput label, .stTextArea label, .stNumberInput label, div[data-testid="stForm"] label {
        color: #38bdf8 !important;
        font-weight: 700 !important;
        font-size: 1.0rem !important;
    }
    /* Black text inside all input boxes, text areas, and dropdowns */
    input, textarea, div[data-baseweb="select"] > div {
        color: #000000 !important;
        background-color: #ffffff !important;
    }
    .splash-container {
        display: flex;
        flex-direction: column;
        align-items: center;
        justify-content: center;
        padding: 2rem;
    }
    .brand-title {
        font-size: 2.8rem;
        font-weight: 800;
        letter-spacing: 2px;
        background: linear-gradient(90deg, #38bdf8, #818cf8);
        -webkit-background-clip: text;
        -webkit-text-fill-color: transparent;
        text-align: center;
        margin-top: 1rem;
    }
    .brand-subtitle {
        font-size: 1.2rem;
        font-weight: 500;
        color: #94a3b8;
        letter-spacing: 1px;
        text-align: center;
        margin-bottom: 2rem;
    }
    .welcome-banner {
        padding: 1rem;
        background: rgba(56, 189, 248, 0.1);
        border-left: 4px solid #38bdf8;
        border-radius: 4px;
        margin-bottom: 1.5rem;
    }
    .vehicle-badge {
        background: rgba(56, 189, 248, 0.15);
        border: 1px solid #38bdf8;
        border-radius: 6px;
        padding: 0.55rem 0.75rem;
        color: #f8fafc;
        font-weight: 700;
        margin-top: 1.65rem;
    }
    </style>
""", unsafe_allow_html=True)

# ==================== SERIES, VOLUME, GST, STATES, TALUK/DISTRICT & VEHICLE CONFIG ====================
SERIES_PREFIX = "SIK"
SERIES_START = 62594001
SERIES_END = 62594100
USED_BARCODES_FILE = "used_barcodes.json"

SR_NO_START = 101
USED_SR_NO_FILE = "used_sr_nos.json"

VEHICLE_DATA_FILE = "vehicle_schedule_data.json"

VOLUME_NUMBERS = [str(n) for n in range(30, 46)]
GST_OPTIONS = ["29AAHCE2952R1ZV", "/"]

INDIAN_STATES_AND_UTS = [
    "Karnataka",
    "Andhra Pradesh",
    "Arunachal Pradesh",
    "Assam",
    "Bihar",
    "Chhattisgarh",
    "Goa",
    "Gujarat",
    "Haryana",
    "Himachal Pradesh",
    "Jharkhand",
    "Kerala",
    "Madhya Pradesh",
    "Maharashtra",
    "Manipur",
    "Meghalaya",
    "Mizoram",
    "Nagaland",
    "Odisha",
    "Punjab",
    "Rajasthan",
    "Sikkim",
    "Tamil Nadu",
    "Telangana",
    "Tripura",
    "Uttar Pradesh",
    "Uttarakhand",
    "West Bengal",
    "Andaman and Nicobar Islands",
    "Chandigarh",
    "Dadra and Nagar Haveli and Daman and Diu",
    "Delhi",
    "Jammu and Kashmir",
    "Ladakh",
    "Lakshadweep",
    "Puducherry",
    "Inter-State",
]

KARNATAKA_TALUKS_DISTRICTS = [
    "Hoskote/Bangalore Rural",
    "Devanahalli/Bangalore Rural",
    "Doddaballapur/Bangalore Rural",
    "Nelamangala/Bangalore Rural",
    "Bengaluru North/Bengaluru Urban",
    "Bengaluru South/Bengaluru Urban",
    "Bengaluru East/Bengaluru Urban",
    "Anekal/Bengaluru Urban",
    "Yelahanka/Bengaluru Urban",
    "Kolar/Kolar",
    "Bangarapet/Kolar",
    "Malur/Kolar",
    "Mulbagal/Kolar",
    "Srinivasapura/Kolar",
    "KGF/Kolar",
    "Chikkaballapur/Chikkaballapur",
    "Bagepalli/Chikkaballapur",
    "Chintamani/Chikkaballapur",
    "Gauribidanur/Chikkaballapur",
    "Gudibanda/Chikkaballapur",
    "Sidlaghatta/Chikkaballapur",
    "Cheluru/Chikkaballapur",
    "Manchenahalli/Chikkaballapur",
    "Bagalkote/Bagalkote",
    "Badami/Bagalkote",
    "Bilagi/Bagalkote",
    "Hunagunda/Bagalkote",
    "Ilkal/Bagalkote",
    "Jamakhandi/Bagalkote",
    "Mudhol/Bagalkote",
    "Rabkavi Banhatti/Bagalkote",
    "Guledgudda/Bagalkote",
    "Ballari/Ballari",
    "Kampli/Ballari",
    "Kurugodu/Ballari",
    "Sanduru/Ballari",
    "Siruguppa/Ballari",
    "Belagavi/Belagavi",
    "Athani/Belagavi",
    "Bailhongal/Belagavi",
    "Chikkodi/Belagavi",
    "Gokak/Belagavi",
    "Hukkeri/Belagavi",
    "Khanapura/Belagavi",
    "Kitturu/Belagavi",
    "Mudalgi/Belagavi",
    "Nippani/Belagavi",
    "Raybaga/Belagavi",
    "Savadatti/Belagavi",
    "Kagawada/Belagavi",
    "Bidar/Bidar",
    "Aurad/Bidar",
    "Basavakalyana/Bidar",
    "Bhalki/Bidar",
    "Chitgoppa/Bidar",
    "Hulsuru/Bidar",
    "Humnabad/Bidar",
    "Kamalanagara/Bidar",
    "Chamarajanagara/Chamarajanagara",
    "Gundlupete/Chamarajanagara",
    "Hanuru/Chamarajanagara",
    "Kollegala/Chamarajanagara",
    "Yelanduru/Chamarajanagara",
    "Chikkamagaluru/Chikkamagaluru",
    "Ajjampura/Chikkamagaluru",
    "Kaduru/Chikkamagaluru",
    "Kalasa/Chikkamagaluru",
    "Koppa/Chikkamagaluru",
    "Mudigere/Chikkamagaluru",
    "Narasimharajapura/Chikkamagaluru",
    "Sringeri/Chikkamagaluru",
    "Tarikere/Chikkamagaluru",
    "Chitradurga/Chitradurga",
    "Challakere/Chitradurga",
    "Hiriyur/Chitradurga",
    "Holalkere/Chitradurga",
    "Hosadurga/Chitradurga",
    "Molakalmuru/Chitradurga",
    "Mangaluru/Dakshina Kannada",
    "Bantwala/Dakshina Kannada",
    "Belthangady/Dakshina Kannada",
    "Kadaba/Dakshina Kannada",
    "Moodbidri/Dakshina Kannada",
    "Mulki/Dakshina Kannada",
    "Putturu/Dakshina Kannada",
    "Sulya/Dakshina Kannada",
    "Ullal/Dakshina Kannada",
    "Davanagere/Davanagere",
    "Channagiri/Davanagere",
    "Harihara/Davanagere",
    "Honnali/Davanagere",
    "Jagaluru/Davanagere",
    "Nyamathi/Davanagere",
    "Dharwad/Dharwad",
    "Hubballi Urban/Dharwad",
    "Hubballi Rural/Dharwad",
    "Alnavara/Dharwad",
    "Annigeri/Dharwad",
    "Kalghatgi/Dharwad",
    "Kundagolu/Dharwad",
    "Navalgunda/Dharwad",
    "Gadag/Gadag",
    "Gajendragada/Gadag",
    "Lakshmeshwara/Gadag",
    "Mundaragi/Gadag",
    "Naragunda/Gadag",
    "Rona/Gadag",
    "Shirahatti/Gadag",
    "Hassan/Hassan",
    "Aluru/Hassan",
    "Arakalagudu/Hassan",
    "Arasikere/Hassan",
    "Beluru/Hassan",
    "Channarayapattana/Hassan",
    "Holenarsipura/Hassan",
    "Sakleshpura/Hassan",
    "Haveri/Haveri",
    "Byadgi/Haveri",
    "Hangala/Haveri",
    "Hirekeruru/Haveri",
    "Ranibennur/Haveri",
    "Rattihalli/Haveri",
    "Savanuru/Haveri",
    "Shiggavi/Haveri",
    "Kalaburagi/Kalaburagi",
    "Afzalpura/Kalaburagi",
    "Alanda/Kalaburagi",
    "Chincholi/Kalaburagi",
    "Chitapura/Kalaburagi",
    "Jevargi/Kalaburagi",
    "Kalgi/Kalaburagi",
    "Kamalapura/Kalaburagi",
    "Sedam/Kalaburagi",
    "Shahabad/Kalaburagi",
    "Yedrami/Kalaburagi",
    "Madikeri/Kodagu",
    "Somwarpet/Kodagu",
    "Virajpet/Kodagu",
    "Koppal/Koppal",
    "Gangavathi/Koppal",
    "Kanakagiri/Koppal",
    "Karatagi/Koppal",
    "Kukanuru/Koppal",
    "Kushtagi/Koppal",
    "Yelaburga/Koppal",
    "Mandya/Mandya",
    "Krishnarajapet/Mandya",
    "Maddur/Mandya",
    "Malavalli/Mandya",
    "Nagamangala/Mandya",
    "Pandavapura/Mandya",
    "Srirangapatna/Mandya",
    "Mysuru/Mysuru",
    "Heggadadevanakote/Mysuru",
    "Hunsur/Mysuru",
    "Krishnarajanagara/Mysuru",
    "Nanjangud/Mysuru",
    "Periyapatna/Mysuru",
    "Saragur/Mysuru",
    "T. Narasipura/Mysuru",
    "Raichur/Raichur",
    "Devadurga/Raichur",
    "Lingasugur/Raichur",
    "Manvi/Raichur",
    "Maski/Raichur",
    "Sindhanur/Raichur",
    "Sirwar/Raichur",
    "Ramanagara/Ramanagara",
    "Channapatna/Ramanagara",
    "Kanakapura/Ramanagara",
    "Magadi/Ramanagara",
    "Shivamogga/Shivamogga",
    "Bhadravati/Shivamogga",
    "Hosanagara/Shivamogga",
    "Sagara/Shivamogga",
    "Shikaripura/Shivamogga",
    "Soraba/Shivamogga",
    "Thirthahalli/Shivamogga",
    "Tumakuru/Tumakuru",
    "Chiknayakanahalli/Tumakuru",
    "Gubbi/Tumakuru",
    "Koratagere/Tumakuru",
    "Kunigal/Tumakuru",
    "Madhugiri/Tumakuru",
    "Pavagada/Tumakuru",
    "Sira/Tumakuru",
    "Tiptur/Tumakuru",
    "Turuvekere/Tumakuru",
    "Udupi/Udupi",
    "Brahmavara/Udupi",
    "Byndoor/Udupi",
    "Hebri/Udupi",
    "Kapu/Udupi",
    "Karkala/Udupi",
    "Kundapura/Udupi",
    "Karwar/Uttara Kannada",
    "Ankola/Uttara Kannada",
    "Bhatkal/Uttara Kannada",
    "Dandeli/Uttara Kannada",
    "Haliyal/Uttara Kannada",
    "Honnavara/Uttara Kannada",
    "Joida/Uttara Kannada",
    "Kumta/Uttara Kannada",
    "Mundgod/Uttara Kannada",
    "Siddapura/Uttara Kannada",
    "Sirsi/Uttara Kannada",
    "Yellapura/Uttara Kannada",
    "Vijayapura/Vijayapura",
    "Babaleshwar/Vijayapura",
    "Basavana Bagewadi/Vijayapura",
    "Chadachan/Vijayapura",
    "Devara Hipparagi/Vijayapura",
    "Indi/Vijayapura",
    "Kolhar/Vijayapura",
    "Muddebihal/Vijayapura",
    "Nidagundi/Vijayapura",
    "Sindagi/Vijayapura",
    "Talikoti/Vijayapura",
    "Tikota/Vijayapura",
    "Vijayanagara/Vijayanagara",
    "Harapanahalli/Vijayanagara",
    "Hoovina Hadagalli/Vijayanagara",
    "Hagaribommanahalli/Vijayanagara",
    "Kudligi/Vijayanagara",
    "Kotturu/Vijayanagara",
    "Yadgir/Yadgir",
    "Gurmitkal/Yadgir",
    "Shahapur/Yadgir",
    "Surapura/Yadgir",
    "Vadagera/Yadgir",
    "Hunasagi/Yadgir",
]

RAW_VEHICLES = [
    "KA41A9477",
    "KA01AQ3006",
    "ka07B6522",
    "Ka51B7288",
    "Ka40a3959",
    "KA53AA8490",
    "KA53AB5004",
    "Ka53aa5499",
    "KA53AD1333",
    "KA53AD1666",
    "Ka53aa8199",
]

VEHICLE_OPTIONS = [f"{v.strip().upper()} / Tipper" for v in RAW_VEHICLES]

def generate_series_list():
    return [f"{SERIES_PREFIX}{num}" for num in range(SERIES_START, SERIES_END + 1)]

BARCODE_SERIES = generate_series_list()

# Pre-compute duration options once for faster UI rendering
DURATION_OPTIONS = []
TOTAL_MINUTES_LIST = []
for _mins in range(15, 24 * 60 + 1, 15):
    _hrs = _mins // 60
    _rem = _mins % 60
    if _hrs > 0 and _rem > 0:
        _label = f"{_hrs}hrs {_rem} minutes"
    elif _hrs > 0:
        _label = f"{_hrs}hrs"
    else:
        _label = f"{_rem} minutes"
    DURATION_OPTIONS.append(_label)
    TOTAL_MINUTES_LIST.append(_mins)

DEFAULT_DURATION_IDX = DURATION_OPTIONS.index("2hrs 30 minutes") if "2hrs 30 minutes" in DURATION_OPTIONS else 10
MINUTES_LIST = [f"{i:02d}" for i in range(60)]
HOURS_LIST = [0] + list(range(1, 13))

def load_json_set(filepath: str, session_key: str) -> set:
    used = set()
    if os.path.exists(filepath):
        try:
            with open(filepath, "r", encoding="utf-8") as f:
                data = json.load(f)
                if isinstance(data, list):
                    used.update(str(x) for x in data)
        except Exception:
            pass
    if session_key in st.session_state:
        used.update(str(x) for x in st.session_state[session_key])
    return used

def overwrite_json_set(filepath: str, session_key: str, items: list):
    cleaned = sorted({str(x) for x in items})
    st.session_state[session_key] = cleaned
    try:
        with open(filepath, "w", encoding="utf-8") as f:
            json.dump(cleaned, f, indent=2)
    except Exception:
        pass

def save_many_to_json_set(filepath: str, session_key: str, items: list):
    used = load_json_set(filepath, session_key)
    for item in items:
        used.add(str(item))
    overwrite_json_set(filepath, session_key, sorted(used))

def load_used_barcodes() -> set:
    return load_json_set(USED_BARCODES_FILE, "used_barcodes")

def get_next_n_unused_barcodes(count: int) -> list:
    used = load_used_barcodes()
    available = [code for code in BARCODE_SERIES if code not in used]
    return available[:count]

def load_used_sr_nos() -> set:
    used_ints = set()
    for val in load_json_set(USED_SR_NO_FILE, "used_sr_nos"):
        try:
            used_ints.add(int(val))
        except ValueError:
            pass
    return used_ints

def get_next_n_unused_sr_nos(count: int) -> list:
    used_ints = load_used_sr_nos()
    result = []
    candidate = SR_NO_START
    while len(result) < count:
        if candidate not in used_ints:
            result.append(str(candidate))
        candidate += 1
    return result

def set_already_used_count(used_count: int):
    count = max(0, int(used_count))
    bc_used = BARCODE_SERIES[:count]
    sr_used = [str(SR_NO_START + i) for i in range(count)]
    overwrite_json_set(USED_BARCODES_FILE, "used_barcodes", bc_used)
    overwrite_json_set(USED_SR_NO_FILE, "used_sr_nos", sr_used)

def load_vehicle_schedule_data() -> dict:
    data = {}
    if os.path.exists(VEHICLE_DATA_FILE):
        try:
            with open(VEHICLE_DATA_FILE, "r", encoding="utf-8") as f:
                loaded = json.load(f)
                if isinstance(loaded, dict):
                    data.update(loaded)
        except Exception:
            pass
    if "vehicle_schedule_data" in st.session_state and isinstance(st.session_state["vehicle_schedule_data"], dict):
        data.update(st.session_state["vehicle_schedule_data"])
    st.session_state["vehicle_schedule_data"] = data
    return data

def save_vehicle_schedule_data(configs: list):
    mapping = {}
    for cfg in configs:
        mapping[cfg["vehicle_no"]] = {
            "hour": cfg["hour"],
            "minute": cfg["minute"],
            "ampm": cfg["ampm"],
            "duration_label": cfg["duration_label"],
            "ticked": bool(cfg.get("ticked", False)),
        }
    st.session_state["vehicle_schedule_data"] = mapping
    try:
        with open(VEHICLE_DATA_FILE, "w", encoding="utf-8") as f:
            json.dump(mapping, f, indent=2)
    except Exception:
        pass

if "used_barcodes" not in st.session_state:
    st.session_state["used_barcodes"] = sorted(load_used_barcodes())

if "used_sr_nos" not in st.session_state:
    st.session_state["used_sr_nos"] = sorted(str(x) for x in load_used_sr_nos())

if "vehicle_schedule_data" not in st.session_state:
    load_vehicle_schedule_data()

if "selected_vehicles_to_gen" not in st.session_state:
    st.session_state["selected_vehicles_to_gen"] = []

@st.cache_resource
def load_template_bytes(path: str) -> bytes:
    with open(path, "rb") as f:
        return f.read()

# ==================== MULTI-STEP SESSION STATE ROUTING ====================
if "auth_step" not in st.session_state:
    st.session_state["auth_step"] = "splash"

if "operator_name" not in st.session_state:
    st.session_state["operator_name"] = ""

if "authenticated" not in st.session_state:
    st.session_state["authenticated"] = False

# Screen 1: Splash Intro Screen
if st.session_state["auth_step"] == "splash":
    col1, col2, col3 = st.columns([1, 2, 1])
    with col2:
        st.markdown("<div class='splash-container'>", unsafe_allow_html=True)
        try:
            st.image("logo.png", use_container_width=True)
        except Exception:
            st.markdown("<h1 style='text-align: center; color: #38bdf8;'>T & E</h1>", unsafe_allow_html=True)

        st.markdown("<div class='brand-title'>TRAIL & ERROR</div>", unsafe_allow_html=True)
        st.markdown("<div class='brand-subtitle'>Crafted By Punith Kumar N M</div>", unsafe_allow_html=True)

        if st.button("🚀 Proceed to Login", use_container_width=True):
            st.session_state["auth_step"] = "login"
            st.rerun()
        st.markdown("</div>", unsafe_allow_html=True)
    st.stop()

# Screen 2: Login & Operator Name Entry Screen
elif st.session_state["auth_step"] == "login":
    col1, col2, col3 = st.columns([1, 1.5, 1])
    with col2:
        st.markdown("<h2 style='text-align: center; color: #38bdf8;'>🔒 Secure Portal Login</h2>", unsafe_allow_html=True)
        st.write("")

        with st.form("login_form"):
            operator_input = st.text_input("Your Name (Operator)")
            password_input = st.text_input("Access Password", type="password")
            submitted_login = st.form_submit_button("Authenticate", use_container_width=True)

            if submitted_login:
                if not operator_input.strip():
                    st.error("⚠️ Please enter your name.")
                elif password_input == "7505":
                    st.session_state["operator_name"] = operator_input.strip()
                    st.session_state["authenticated"] = True
                    st.session_state["auth_step"] = "app"
                    st.rerun()
                else:
                    st.error("❌ Incorrect password. Please try again.")

        if st.button("⬅️ Back to Home"):
            st.session_state["auth_step"] = "splash"
            st.rerun()
    st.stop()

# ==================== MAIN APP SCREEN (SCREEN 3) ====================
st.markdown(f"""
    <div class='welcome-banner'>
        <h3 style='margin:0; color: #38bdf8;'>👋 Welcome, {st.session_state["operator_name"]}!</h3>
        <p style='margin:0; color: #cbd5e1;'>Series progress and vehicle schedule settings are saved automatically.</p>
    </div>
""", unsafe_allow_html=True)

st.title("A5 Mineral Dispatch Permit — Batch Generator")

def select_with_other(label, options, default_val):
    choice = st.selectbox(label, options + ["Others"])
    if choice == "Others":
        return st.text_input(f"Custom {label}", default_val)
    return choice

# Series status & sync control
used_barcodes_set = load_used_barcodes()
used_barcodes_count = len([c for c in BARCODE_SERIES if c in used_barcodes_set])
remaining_barcodes_count = len(BARCODE_SERIES) - used_barcodes_count
next_sr_preview = get_next_n_unused_sr_nos(1)[0]
next_bc_preview = get_next_n_unused_barcodes(1)
next_bc_text = next_bc_preview[0] if next_bc_preview else "NONE LEFT"

with st.expander("🔢 Series Sync & Backup (Set Already Generated Count / Export JSON)", expanded=False):
    sc1, sc2, sc3 = st.columns([2, 1, 1])
    with sc1:
        already_done_count = st.number_input(
            "Already Generated Count (e.g. enter 15 so next starts at #16)",
            min_value=0,
            max_value=len(BARCODE_SERIES),
            value=used_barcodes_count,
            step=1
        )
    with sc2:
        st.write("")
        st.write("")
        if st.button("Set Used Count", use_container_width=True):
            set_already_used_count(int(already_done_count))
            st.success(f"Updated! Next will start from # {int(already_done_count) + 1}.")
            st.rerun()
    with sc3:
        st.write("")
        st.write("")
        backup_payload = json.dumps({
            "used_barcodes": sorted(load_used_barcodes()),
            "used_sr_nos": sorted(str(x) for x in load_used_sr_nos()),
            "vehicle_schedule_data": load_vehicle_schedule_data(),
        }, indent=2)
        st.download_button(
            label="Export State (.json)",
            data=backup_payload,
            file_name="permit_series_and_vehicles_backup.json",
            mime="application/json",
            use_container_width=True
        )

top_c1, top_c2 = st.columns(2)
with top_c1:
    barcode_mode = st.selectbox(
        "Barcode Source",
        ["Auto Series (SIK62594001 - SIK62594100)", "Custom Text"]
    )
    if barcode_mode == "Custom Text":
        manual_barcode = st.text_input("Custom Barcode Text (Applied to generated slips)", "MYZ117332769")
        is_series_barcode = False
    else:
        manual_barcode = ""
        is_series_barcode = True
        st.info(f"Next Barcode: **{next_bc_text}** (Used: {used_barcodes_count} | Remaining: {remaining_barcodes_count})")

with top_c2:
    sr_no_mode = st.selectbox(
        "Sr No Source",
        ["Auto Series (101 to Infinity)", "Custom Text"]
    )
    if sr_no_mode == "Custom Text":
        manual_sr_no = st.text_input("Custom Starting Sr No", "101")
        is_series_sr_no = False
    else:
        manual_sr_no = ""
        is_series_sr_no = True
        st.info(f"Next Sr No: **{next_sr_preview}** (Auto-increments for each slip)")

saved_veh_map = load_vehicle_schedule_data()

# Bulk Tick / Untick buttons across all 11 vehicle rows
st.markdown("---")
st.subheader("1. Vehicle-Wise Time, Duration & Tick Option (All 11 Vehicles)")
tick_col1, tick_col2, _ = st.columns([1.3, 1.3, 4.4])
with tick_col1:
    if st.button("☑️ Tick All Vehicles", use_container_width=True):
        updated_map = load_vehicle_schedule_data()
        for idx, veh_label in enumerate(VEHICLE_OPTIONS):
            st.session_state[f"veh_tick_chk_{idx}"] = True
            entry = dict(updated_map.get(veh_label, {}))
            entry["ticked"] = True
            updated_map[veh_label] = entry
        st.session_state["vehicle_schedule_data"] = updated_map
        try:
            with open(VEHICLE_DATA_FILE, "w", encoding="utf-8") as f:
                json.dump(updated_map, f, indent=2)
        except Exception:
            pass
        st.rerun()
with tick_col2:
    if st.button("⬜ Untick All Vehicles", use_container_width=True):
        updated_map = load_vehicle_schedule_data()
        for idx, veh_label in enumerate(VEHICLE_OPTIONS):
            st.session_state[f"veh_tick_chk_{idx}"] = False
            entry = dict(updated_map.get(veh_label, {}))
            entry["ticked"] = False
            updated_map[veh_label] = entry
        st.session_state["vehicle_schedule_data"] = updated_map
        try:
            with open(VEHICLE_DATA_FILE, "w", encoding="utf-8") as f:
                json.dump(updated_map, f, indent=2)
        except Exception:
            pass
        st.rerun()

vehicle_configs = []
for idx, veh_label in enumerate(VEHICLE_OPTIONS):
    v_saved = saved_veh_map.get(veh_label, {})
    def_hr = v_saved.get("hour", 6)
    def_hr_idx = HOURS_LIST.index(def_hr) if def_hr in HOURS_LIST else 6
    def_min = v_saved.get("minute", "10")
    def_min_idx = MINUTES_LIST.index(def_min) if def_min in MINUTES_LIST else 10
    def_ap = v_saved.get("ampm", "AM")
    def_ap_idx = ["AM", "PM"].index(def_ap) if def_ap in ["AM", "PM"] else 0
    def_dur = v_saved.get("duration_label", DURATION_OPTIONS[DEFAULT_DURATION_IDX])
    def_dur_idx = DURATION_OPTIONS.index(def_dur) if def_dur in DURATION_OPTIONS else DEFAULT_DURATION_IDX
    def_tick = bool(v_saved.get("ticked", False))

    vc1, vc2, vc3, vc4, vc5, vc6 = st.columns([2.2, 0.9, 0.9, 1.0, 1.7, 0.9])
    with vc1:
        st.markdown(f"<div class='vehicle-badge'>#{idx + 1} &nbsp; {veh_label}</div>", unsafe_allow_html=True)
    with vc2:
        v_hour = st.selectbox("Hour", HOURS_LIST, index=def_hr_idx, key=f"veh_hr_{idx}")
    with vc3:
        v_min = st.selectbox("Minute", MINUTES_LIST, index=def_min_idx, key=f"veh_min_{idx}")
    with vc4:
        v_ampm = st.selectbox("AM/PM", ["AM", "PM"], index=def_ap_idx, key=f"veh_ap_{idx}")
    with vc5:
        v_dur = st.selectbox("Validity Duration", DURATION_OPTIONS, index=def_dur_idx, key=f"veh_dur_{idx}")
    with vc6:
        st.write("")
        st.write("")
        v_tick = st.checkbox("Tick", value=def_tick, key=f"veh_tick_chk_{idx}")

    vehicle_configs.append({
        "vehicle_no": veh_label,
        "hour": v_hour,
        "minute": v_min,
        "ampm": v_ampm,
        "duration_label": v_dur,
        "ticked": v_tick,
    })

# Select Vehicle to Generate placed after the vehicle rows
st.markdown("---")
st.subheader("2. Select Vehicle to Generate")
chosen_vehicles = st.multiselect(
    "Select Vehicle to Generate",
    options=VEHICLE_OPTIONS,
    default=st.session_state["selected_vehicles_to_gen"],
    placeholder="Empty — click to select vehicle number(s) to generate...",
    key="vehicle_multiselect_widget"
)
st.session_state["selected_vehicles_to_gen"] = chosen_vehicles

sel_btn1, sel_btn2, _ = st.columns([1.2, 1.2, 4.6])
with sel_btn1:
    if st.button("Select All", use_container_width=True):
        st.session_state["selected_vehicles_to_gen"] = list(VEHICLE_OPTIONS)
        st.rerun()
with sel_btn2:
    if st.button("Clear", use_container_width=True):
        st.session_state["selected_vehicles_to_gen"] = []
        st.rerun()

with st.form("batch_permit_form"):
    st.subheader("3. Common Permit Details (Applied to Generated Slips)")
    col1, col2 = st.columns(2)

    with col1:
        form_ap_no = st.text_input("Form AP No", "BLRNSWP54230069")
        mdp_no = st.text_input("MDP No", "BLRNSWP5423000069")
        lease_no = st.text_input("Lease No", "BLRNSWP54")
        lease_name = st.text_input("Lease Name", "Sobhamma S")
        dsc_no = st.text_input("DSC No", "/")

        gst_choice = st.selectbox("GST No", GST_OPTIONS + ["Custom Text"], index=0)
        if gst_choice == "Custom Text":
            gst_no = st.text_input("Custom GST No", "29AAHCE2952R1ZV").strip().upper()
        else:
            gst_no = gst_choice

        type_of_land = select_with_other("Type of Land", ["Revenue", "Patta Land", "Forest"], "Revenue")
        taluk_district = select_with_other("Taluk/District", KARNATAKA_TALUKS_DISTRICTS, "Hoskote/Bangalore Rural")
        loading_place = select_with_other("Loading Place", ["Gullahalli"], "Gullahalli")

        qty_num = st.number_input("Quantity Number", value=36.0, step=0.01)
        qty_unit = st.selectbox("Quantity Unit", ["Metric Ton (MT)", "Others"])
        if qty_unit == "Others":
            qty_unit_custom = st.text_input("Custom Unit", "Metric Ton (MT)")
            quantity = f"{qty_num} {qty_unit_custom}"
        else:
            quantity = f"{qty_num} {qty_unit}"

    with col2:
        mdp_type = select_with_other("MDP Type", ["MT"], "MT")

        purpose_choice = st.selectbox("Form AP Purpose", INDIAN_STATES_AND_UTS + ["Custom Text"], index=0)
        if purpose_choice == "Custom Text":
            form_ap_purpose = st.text_input("Custom Form AP Purpose", "Karnataka").strip()
        else:
            form_ap_purpose = purpose_choice

        mineral_grade = select_with_other("Mineral / Grade", ["Murram", "Building Stone", "M-Sand"], "Murram")

        volume_choice = st.selectbox("Total Volume", VOLUME_NUMBERS + ["Custom Text"], index=0)
        if volume_choice == "Custom Text":
            total_volume = st.text_input("Custom Total Volume Text", "0.00")
        else:
            total_volume = volume_choice

        total_blocks = st.text_input("Total Block(s)", "0")

        total_amount_paid = st.text_area(
            "Total Amount Paid",
            "3666.97(Royalty :3486.91, DMF: 180.06,APP: 0, AAPP: 900. 30, TCS: 36.01 ,)"
        )
        buyer = st.text_input("Buyer", "EM Bricks PVT LTD")
        route = st.text_area(
            "Route",
            "Sy no 60, 1st Cross Road, Shree Ganesha Temple, Hunnigere, Bengaluru, Bengaluru Urban, Karnataka, 562130, 93 KM"
        )

        v_start_date = st.date_input("Start Date (All Vehicles)", datetime.date(2026, 10, 10), min_value=datetime.date(2000, 1, 1))
        check_post = st.text_input("Check Post", "No Checkpost")
        crusher_unit = st.text_input("Crusher Unit", "-")
        mobile_no = st.text_input("Mobile No", "9876543210")
        destination = st.text_area("Destination", "Hunnigere, Bengaluru, Bengaluru Urban, Karnataka, (KA) – 562130 93 Km")
        copy_type = "Leaseholder Copy"

    submitted = st.form_submit_button("Generate & Save Selected Slips", use_container_width=True)

if submitted:
    save_vehicle_schedule_data(vehicle_configs)

    active_selection = st.session_state.get("selected_vehicles_to_gen", [])
    if not active_selection:
        st.warning("No vehicle selected in 'Select Vehicle to Generate'. Please select vehicle(s) or click 'Select All' before generating.")
        st.stop()

    # Preserve canonical order from VEHICLE_OPTIONS
    selected_set = set(active_selection)
    selected_vehicles = [cfg for cfg in vehicle_configs if cfg["vehicle_no"] in selected_set]
    num_to_generate = len(selected_vehicles)

    # Allocate barcodes
    if is_series_barcode:
        allocated_barcodes = get_next_n_unused_barcodes(num_to_generate)
        if len(allocated_barcodes) < num_to_generate:
            st.error(
                f"Only {len(allocated_barcodes)} unused barcodes left in SIK62594001–SIK62594100, "
                f"but you selected {num_to_generate} vehicles."
            )
            st.stop()
    else:
        base_code = manual_barcode.strip() or "CUSTOM"
        allocated_barcodes = [base_code for _ in range(num_to_generate)]

    # Allocate Sr Nos
    if is_series_sr_no:
        allocated_sr_nos = get_next_n_unused_sr_nos(num_to_generate)
    else:
        raw_sr = manual_sr_no.strip()
        if raw_sr.isdigit():
            start_int = int(raw_sr)
            allocated_sr_nos = [str(start_int + i) for i in range(num_to_generate)]
        else:
            allocated_sr_nos = [raw_sr or "101" for _ in range(num_to_generate)]

    # Persist used series numbers right away so progress is saved immediately
    if is_series_barcode:
        save_many_to_json_set(USED_BARCODES_FILE, "used_barcodes", allocated_barcodes)
    if is_series_sr_no:
        save_many_to_json_set(USED_SR_NO_FILE, "used_sr_nos", allocated_sr_nos)

    raw_template_bytes = load_template_bytes("format.docx")
    zip_buffer = BytesIO()
    generated_summary = []

    with zipfile.ZipFile(zip_buffer, "w", zipfile.ZIP_DEFLATED) as zf:
        for i, cfg in enumerate(selected_vehicles):
            sr_no = allocated_sr_nos[i]
            barcode = allocated_barcodes[i]
            vehicle_no = cfg["vehicle_no"]
            start_hour = cfg["hour"]
            start_min = cfg["minute"]
            start_ampm = cfg["ampm"]
            selected_duration_label = cfg["duration_label"]
            selected_total_minutes = TOTAL_MINUTES_LIST[DURATION_OPTIONS.index(selected_duration_label)]

            h_24 = start_hour
            if start_ampm == "PM" and start_hour != 12:
                h_24 += 12
            elif start_ampm == "AM" and start_hour == 12:
                h_24 = 0

            start_dt = datetime.datetime.combine(v_start_date, datetime.time(h_24, int(start_min)))
            end_dt = start_dt + datetime.timedelta(minutes=selected_total_minutes)

            start_date_str = v_start_date.strftime('%d/%m/%Y')
            start_time_str = f"{start_hour}:{start_min} {start_ampm}"
            start_date_time = f"{start_date_str} {start_time_str}"

            end_date_str = end_dt.strftime('%d/%m/%Y')
            end_hour_12 = end_dt.strftime('%I').lstrip('0') or "12"
            end_min_str = end_dt.strftime('%M')
            end_ampm_str = end_dt.strftime('%p')
            end_time_str = f"{end_hour_12}:{end_min_str} {end_ampm_str}"

            validity_str = f"{start_date_time} to {end_date_str} {end_time_str} ({selected_duration_label})"

            doc = DocxTemplate(BytesIO(raw_template_bytes))

            qr_data = (
                f"Form AP No: {form_ap_no} / "
                f"MDP No: {mdp_no} / "
                f"Quantity: {quantity} / "
                f"Date and Time: {validity_str} / "
                f"Vehicle Number: {vehicle_no} / "
                f"Buyer: {buyer} / "
                f"Mineral and Grade: {mineral_grade} / "
                f"Bar code: {barcode} / "
                f"Destination: {destination}"
            )

            qr = qrcode.QRCode(box_size=4, border=1)
            qr.add_data(qr_data)
            qr.make(fit=True)
            qr_img = qr.make_image(fill_color="black", back_color="white")

            qr_io = BytesIO()
            qr_img.save(qr_io, format="PNG")
            qr_io.seek(0)

            inline_qr = InlineImage(doc, qr_io, width=Inches(0.75))

            context = {
                "form_ap_no": form_ap_no,
                "sr_no": sr_no,
                "mdp_no": mdp_no,
                "lease_no": lease_no,
                "barcode": barcode,
                "lease_name": lease_name,
                "dsc_no": dsc_no,
                "gst_no": gst_no,
                "type_of_land": type_of_land,
                "taluk_district": taluk_district,
                "loading_place": loading_place,
                "quantity": quantity,
                "mdp_type": mdp_type,
                "form_ap_purpose": form_ap_purpose,
                "mineral_grade": mineral_grade,
                "total_volume": total_volume.strip(),
                "total_blocks": total_blocks,
                "total_amount_paid": total_amount_paid,
                "buyer": buyer,
                "route": route.strip(),
                "start_date_time": start_date_time,
                "validity": validity_str,
                "check_post": check_post,
                "vehicle_no": vehicle_no,
                "crusher_unit": crusher_unit,
                "mobile_no": mobile_no,
                "destination": destination,
                "copy_type": copy_type,
                "qr_code": inline_qr
            }

            doc.render(context)

            doc_io = BytesIO()
            doc.save(doc_io)
            clean_veh = vehicle_no.split("/")[0].strip()
            file_entry_name = f"Permit_{sr_no}_{clean_veh}_{barcode}.docx"
            zf.writestr(file_entry_name, doc_io.getvalue())

            generated_summary.append({
                "Sr No": sr_no,
                "Vehicle": vehicle_no,
                "Barcode": barcode,
                "Start Time": start_time_str,
                "Duration": selected_duration_label,
                "Ticked": "Yes" if cfg.get("ticked") else "No",
            })

    zip_buffer.seek(0)
    st.session_state["batch_zip_bytes"] = zip_buffer.getvalue()
    st.session_state["batch_zip_name"] = f"Permits_Batch_{allocated_sr_nos[0]}_to_{allocated_sr_nos[-1]}.zip"
    st.session_state["batch_summary"] = generated_summary

if "batch_zip_bytes" in st.session_state:
    st.success(f"Saved & Ready: **{len(st.session_state['batch_summary'])}** A5 Permit documents packed into a single ZIP file!")
    st.table(st.session_state["batch_summary"])

    st.download_button(
        label="Download All Generated Slips (.ZIP)",
        data=st.session_state["batch_zip_bytes"],
        file_name=st.session_state["batch_zip_name"],
        mime="application/zip",
        use_container_width=True
    )
