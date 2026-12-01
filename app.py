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
    .stTextInput label, .stSelectbox label, .stDateInput label, .stTextArea label, .stNumberInput label, div[data-testid="stForm"] label {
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

# ==================== SERIES, VOLUME, GST, STATES, TALUK/DISTRICT & VEHICLES ====================
SERIES_PREFIX = "SIK"
SERIES_START = 62594001
SERIES_END = 62594100
USED_BARCODES_FILE = "used_barcodes.json"

SR_NO_START = 101
USED_SR_NO_FILE = "used_sr_nos.json"

ALL_TEXTS_FILE = "all_column_texts.json"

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
HOURS_LIST = list(range(1, 13))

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

def save_many_to_json_set(filepath: str, session_key: str, items: list):
    used = load_json_set(filepath, session_key)
    for item in items:
        used.add(str(item))
    st.session_state[session_key] = sorted(used)
    try:
        with open(filepath, "w", encoding="utf-8") as f:
            json.dump(sorted(used), f, indent=2)
    except Exception:
        pass

def load_used_barcodes():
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

# ==================== ALL-TIME PER-COLUMN TEXT STORE ====================
def load_all_column_texts() -> dict:
    store = {}
    if os.path.exists(ALL_TEXTS_FILE):
        try:
            with open(ALL_TEXTS_FILE, "r", encoding="utf-8") as f:
                data = json.load(f)
                if isinstance(data, dict):
                    for k, v in data.items():
                        if isinstance(v, list):
                            store[k] = [str(item) for item in v if str(item).strip()]
        except Exception:
            pass
    if "all_column_texts" in st.session_state and isinstance(st.session_state["all_column_texts"], dict):
        for k, v in st.session_state["all_column_texts"].items():
            existing = store.get(k, [])
            for item in v:
                s_item = str(item)
                if s_item.strip() and s_item not in existing:
                    existing.append(s_item)
            store[k] = existing
    st.session_state["all_column_texts"] = store
    return store

def record_column_texts(field_values: dict):
    store = load_all_column_texts()
    for field_name, val in field_values.items():
        if val is None:
            continue
        s_val = str(val).strip()
        if not s_val:
            continue
        col_list = store.get(field_name, [])
        if s_val in col_list:
            col_list.remove(s_val)
        col_list.insert(0, s_val)
        store[field_name] = col_list
    st.session_state["all_column_texts"] = store
    try:
        with open(ALL_TEXTS_FILE, "w", encoding="utf-8") as f:
            json.dump(store, f, indent=2)
    except Exception:
        pass

def saved_text_picker(picker_label: str, field_key: str, default_value: str) -> str:
    """Shows previously entered texts for this specific column so selecting one fills it immediately."""
    store = st.session_state.get("all_column_texts", {})
    saved_items = store.get(field_key, [])
    options = ["-- Keep Current / Type Below --"] + saved_items
    chosen = st.selectbox(
        picker_label,
        options,
        index=0,
        key=f"picker_{field_key}"
    )
    if chosen != "-- Keep Current / Type Below --":
        return chosen
    return default_value

if "all_column_texts" not in st.session_state:
    load_all_column_texts()

if "used_barcodes" not in st.session_state:
    st.session_state["used_barcodes"] = sorted(load_used_barcodes())

if "used_sr_nos" not in st.session_state:
    st.session_state["used_sr_nos"] = sorted(str(x) for x in load_used_sr_nos())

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
        <p style='margin:0; color: #cbd5e1;'>Every text you enter in any column is saved permanently and shown right on that column whenever you want to reuse it.</p>
    </div>
""", unsafe_allow_html=True)

st.title("A5 Mineral Dispatch Permit — Batch Generator")

col_texts_store = load_all_column_texts()

with st.expander("💾 All Saved Column Texts (Permanent History & Backup)", expanded=False):
    st.download_button(
        label="Export All Saved Column Texts (.json)",
        data=json.dumps(col_texts_store, indent=2),
        file_name="All_Saved_Column_Texts.json",
        mime="application/json"
    )
    uploaded_texts = st.file_uploader("Import Saved Column Texts (.json)", type=["json"])
    if uploaded_texts is not None:
        try:
            imported_dict = json.load(uploaded_texts)
            if isinstance(imported_dict, dict):
                for k, v in imported_dict.items():
                    if isinstance(v, list):
                        for item in v:
                            record_column_texts({k: item})
                st.success("Imported saved column texts successfully!")
                st.rerun()
        except Exception as e:
            st.error(f"Could not import JSON: {e}")

# Series status
