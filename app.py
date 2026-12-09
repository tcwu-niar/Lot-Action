import streamlit as st
import streamlit.components.v1 as components
import pandas as pd
import requests
import datetime
import time      
import re
import concurrent.futures
import html as html_lib
from io import StringIO

# =========================================================================
# 1. 系統全域基礎配置、RWD 響應式樣式與捲軸位置鎖定器
# =========================================================================
st.set_page_config(
    layout="wide",
    page_title="TSRI Lot Tracing System",
    initial_sidebar_state="collapsed"
)

# 全域 RWD 響應式 CSS + 消除表格重繪殘影樣式 + 關閉自動捲動錨點偏移
st.markdown("""
<style>
/* 停用瀏覽器預設的 overflow-anchor，避免元件局部重繪時自動把捲軸拉回頂部 */
* {
    overflow-anchor: none !important;
}

div[data-baseweb="tab-list"] {
    overflow-x: auto !important;
    overflow-y: hidden !important;
    flex-wrap: nowrap !important;
    -webkit-overflow-scrolling: touch;
    scrollbar-width: thin;
    gap: 6px;
}
div[data-baseweb="tab-list"] button {
    white-space: nowrap !important;
    flex-shrink: 0 !important;
}

/* 隱藏 Streamlit 切換表格 Key 時瞬間產生的半透明舊元件殘影 */
[data-stale="true"] {
    opacity: 1 !important;
    transition: none !important;
}

.rwd-table-scroll {
    width: 100%;
    overflow-x: auto;
    -webkit-overflow-scrolling: touch;
    margin-top: 8px;
    margin-bottom: 12px;
    border-radius: 6px;
}

.ksr-legend {
    font-size: 13px;
    line-height: 1.6;
    font-weight: bold;
}
.ksr-title {
    font-size: 30px;
    font-weight: bold;
    color: #b30000;
    text-align: center;
    line-height: 1.2;
    padding-bottom: 2px;
}
.ksr-divider {
    border-bottom: 3px solid #b8860b;
    margin-top: 4px;
    margin-bottom: 16px;
}

/* 縮小 KSR、Bank Wafers 與 Shipped Wafers 右上角下拉式選單尺寸 */
div[data-testid="stSelectbox"]:has(input[aria-label="ksr_shuttle_filter"]) div[data-baseweb="select"] > div,
div[data-testid="stSelectbox"]:has(input[aria-label="bank_shuttle_filter"]) div[data-baseweb="select"] > div,
div[data-testid="stSelectbox"]:has(input[aria-label="shipped_shuttle_filter"]) div[data-baseweb="select"] > div,
.ksr-compact-filter div[data-baseweb="select"] > div {
    min-height: 32px !important;
    height: 32px !important;
    font-size: 13px !important;
    padding-top: 0px !important;
    padding-bottom: 0px !important;
}

.mobile-swipe-hint {
    display: none;
    font-size: 12px;
    color: #6c757d;
    margin-bottom: 6px;
}

@media screen and (max-width: 768px) {
    .block-container {
        padding-top: 2.2rem !important;
        padding-left: 0.75rem !important;
        padding-right: 0.75rem !important;
        padding-bottom: 2rem !important;
    }
    .app-main-title {
        font-size: 18px !important;
        padding-top: 0.4rem !important;
        padding-bottom: 0.5rem !important;
    }
    div[role="dialog"] {
        width: 96vw !important;
        max-width: 96vw !important;
        margin: 0 auto !important;
    }
    .stButton > button {
        min-height: 42px !important;
        font-size: 15px !important;
    }
    div[role="radiogroup"] {
        gap: 8px !important;
        flex-wrap: wrap !important;
    }
    .ksr-title {
        font-size: 22px;
        margin: 4px 0;
    }
    .ksr-legend {
        display: flex;
        gap: 12px;
        flex-wrap: wrap;
        justify-content: center;
        font-size: 12px;
    }
    .ksr-legend br {
        display: none;
    }
    .mobile-swipe-hint {
        display: block;
    }
}
</style>
""", unsafe_allow_html=True)

# 前端捲軸位置鎖定腳本：攔截勾選與彈出視窗開關造成的瞬間捲軸歸零，維持原閱讀位置
components.html(
    """
    <script>
    (function() {
        try {
            const pWin = window.parent;
            const pDoc = pWin.document;
            if (pWin.__tsriScrollKeeperInstalled) return;
            pWin.__tsriScrollKeeperInstalled = true;

            function getScroller() {
                return pDoc.querySelector('section.main') || pDoc.querySelector('[data-testid="stAppViewContainer"]') || pDoc.scrollingElement || pDoc.documentElement;
            }

            let savedTop = 0;
            let lastInteractTime = 0;
            let isTabSwitch = false;

            const recordPos = (e) => {
                if (e && e.target && e.target.closest && e.target.closest('[data-baseweb="tab-list"]')) {
                    isTabSwitch = true;
                    savedTop = 0;
                    return;
                }
                isTabSwitch = false;
                const sc = getScroller();
                if (sc && sc.scrollTop > 0) {
                    savedTop = sc.scrollTop;
                }
                lastInteractTime = Date.now();
            };

            pDoc.addEventListener('pointerdown', recordPos, true);
            pDoc.addEventListener('keydown', recordPos, true);

            const observer = new MutationObserver(() => {
                if (isTabSwitch) return;
                if (Date.now() - lastInteractTime < 1800 && savedTop > 15) {
                    const sc = getScroller();
                    if (sc && sc.scrollTop < 10) {
                        sc.scrollTop = savedTop;
                        requestAnimationFrame(() => {
                            if (sc.scrollTop < 10) sc.scrollTop = savedTop;
                        });
                    }
                }
            });

            observer.observe(pDoc.body, { childList: true, subtree: true });
        } catch (err) {}
    })();
    </script>
    """,
    height=0,
)

if "search_wafer_id_history" not in st.session_state:
    st.session_state.search_wafer_id_history = ""

if "ongoing_table_ver" not in st.session_state:
    st.session_state.ongoing_table_ver = 0

if "ongoing_dialog_open" not in st.session_state:
    st.session_state.ongoing_dialog_open = False

st.markdown("<div class='app-main-title' style='font-size: 20px; font-weight: bold; padding-top: 0.2rem; padding-bottom: 0.8rem;'>TSRI Lot Tracing System</div>", unsafe_allow_html=True)

MY_ORGANIZATION_GAS_URL = "https://script.google.com/macros/s/AKfycbxSpHeSlbCyMgn0cH60fh62eM_nYoaCwkSCZF1UJMTeC-3z1wQJ1RVLXge1kvzadmKM/exec"
SPREADSHEET_ID = "1RQt29KIb4rkVo4A-Y3GouMAezYEBakb1q283d1sgdZU"

def clean_step(val):
    s = str(val).strip()
    if not s or s in ["nan", "NaN", "None"]:
        return ""
    try:
        f_val = float(s)
        if abs(f_val - round(f_val)) < 1e-6:
            return str(int(round(f_val)))
        else:
            return f"{f_val:.2f}"
    except:
        if s.endswith(".0"):
            return s[:-2]
        return s

def gas_safe_step(val):
    s = str(val).strip()
    try:
        f = round(float(s), 2)
        if f.is_integer():
            return str(int(f))
        return str(f)
    except:
        return s

def extract_lot_id_tag(wid):
    s = str(wid).strip()
    m = re.search(r'(lot\s*\d+)', s, re.IGNORECASE)
    if m:
        num = re.findall(r'\d+', m.group(1))[0]
        return f"Lot{num}"
    if "-" in s:
        return s.split("-")[0].strip()
    return ""

# 統一日期格式為 YYYY-MM-DD (例如 2026/7/31、2026/3/9 -> 2026-07-31、2026-03-09)
def normalize_date_str(raw_val, allow_fallback_text=False):
    s = str(raw_val).strip()
    if not s or s.upper() in ["NAN", "NONE", "BANK", "HOLD", "INPR", "SCRP"]:
        return ""
    date_token = s.split(" ")[0].strip()
    m = re.match(r'^(\d{4})[-/\.](\d{1,2})[-/\.](\d{1,2})$', date_token)
    if m:
        y, mo, d = int(m.group(1)), int(m.group(2)), int(m.group(3))
        return f"{y:04d}-{mo:02d}-{d:02d}"
    try:
        dt = pd.to_datetime(s)
        if pd.notna(dt):
            return dt.strftime("%Y-%m-%d")
    except Exception:
        pass
    return s if allow_fallback_text else date_token

def find_est_ship_col(columns):
    for c in columns:
        cl = str(c).strip().lower()
        if any(k in cl for k in ["預計出貨", "預估出貨", "出貨日", "est. ship", "est ship", "estimated ship", "ship date", "delivery"]):
            return c
    return None

def find_tech_col(columns):
    for c in columns:
        cl = str(c).strip().lower()
        if cl in ["tech.", "tech", "technology"]:
            return c
    for c in columns:
        cl = str(c).strip().lower()
        if "tech" in cl:
            return c
    return None

# 依據 Tech. 決定總步數分母：TSV1.5 以 116 步計算，TSV1.0 (及其他預設) 以 92 步計算
def get_total_main_steps(tech_val):
    t = str(tech_val).strip().upper().replace(" ", "")
    if "1.5" in t:
        return 116
    return 92

# 相容各版本 Streamlit 的局部刷新裝飾器 (@st.fragment)，勾選或點擊按鈕時不重新執行整頁與不重讀資料
def optional_fragment(func):
    if hasattr(st, "fragment"):
        return st.fragment(func)
    if hasattr(st, "experimental_fragment"):
        return st.experimental_fragment(func)
    return func

# 強韌版 Google Sheets 下載器：母表強制使用 /export?format=csv&gid=0 保留 BANK / HOLD / SCRP 原始文字
@st.cache_data(ttl=120, show_spinner=False)
def _download_sheet_from_google(sheet_name="route_template"):
    headers = {
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36"
    }
    enc_sheet = requests.utils.quote(sheet_name)
    if sheet_name == "route_template":
        candidate_urls = [
            f"https://docs.google.com/spreadsheets/d/{SPREADSHEET_ID}/export?format=csv&gid=0"
        ]
    else:
        candidate_urls = [
            f"https://docs.google.com/spreadsheets/d/{SPREADSHEET_ID}/gviz/tq?tqx=out:csv&sheet={enc_sheet}"
        ]

    last_err = ""
    for url in candidate_urls:
        for _ in range(2):
            try:
                response = requests.get(url, headers=headers, timeout=25)
                if response.status_code == 200:
                    head_sample = response.text[:300].lstrip().lower()
                    if head_sample.startswith("<!doctype html") or head_sample.startswith("<html"):
                        last_err = "試算表共用權限受阻（回傳了 Google 登入頁），請確認試算表權限設為「知道連結的任何人皆可檢視」"
                        break
                    
                    df_data = pd.read_csv(StringIO(response.text), dtype=str)
                    if df_data.empty and len(df_data.columns) <= 1:
                        last_err = f"分頁 `{sheet_name}` 目前無資料或分頁名稱不符"
                        continue

                    df_data.columns = [str(c).strip().replace('\n', '').replace('\r', '') for c in df_data.columns]
                    df_data = df_data.fillna("")
                    for col in df_data.columns:
                        df_data[col] = df_data[col].astype(str).str.strip()
                        df_data[col] = df_data[col].replace({"nan": "", "NaN": "", "None": ""})
                    return df_data
                else:
                    last_err = f"Google 伺服器回傳 HTTP {response.status_code}"
            except Exception as e:
                last_err = f"網路連線逾時或異常 ({e})"
            time.sleep(0.6)

    raise RuntimeError(last_err)

def fetch_route_data_via_csv(sheet_name="route_template"):
    backup_key = f"_last_good_df_{sheet_name}"
    try:
        df = _download_sheet_from_google(sheet_name)
        st.session_state[backup_key] = df
        return df, "Connected"
    except Exception as e:
        err_msg = str(e)
        if backup_key in st.session_state and not st.session_state[backup_key].empty:
            return st.session_state[backup_key], f"Cached ({err_msg})"
        return pd.DataFrame(), err_msg

def build_log_hold_note_map(df_logs):
    hold_map = {}
    if df_logs is None or df_logs.empty:
        return hold_map
    lw_cols = [c for c in df_logs.columns if "wafer" in str(c).lower() or "晶圓" in str(c)]
    ls_col = next((c for c in df_logs.columns if "step" in str(c).lower()), "Step")
    lh_col = next((c for c in df_logs.columns if "hold note" in str(c).lower()), "Hold Note")
    la_col = next((c for c in df_logs.columns if "action" in str(c).lower()), "Action")
    if lw_cols and ls_col in df_logs.columns and lh_col in df_logs.columns:
        lw_col = lw_cols[0]
        for _, lrow in df_logs.iterrows():
            k = (str(lrow.get(lw_col, "")).strip().upper(), clean_step(lrow.get(ls_col, "")))
            act_v = str(lrow.get(la_col, "")).strip().upper()
            note_v = str(lrow.get(lh_col, "")).strip()
            if act_v in ["HOLD", "SCRAP", "SCRP"] and note_v:
                hold_map[k] = note_v
            elif act_v in ["UNHOLD", "UNSCRAP"]:
                hold_map.pop(k, None)
    return hold_map

def make_auto_dismiss_dialog(title, width="large"):
    try:
        return st.dialog(title, width=width, on_dismiss="rerun")
    except TypeError:
        return st.dialog(title, width=width)

# =========================================================================
# 1.5 純向量無背景 Process Flow SVG 產生器 (W2W 含 POR / BKM 上下雙流程)
# =========================================================================
def build_process_flow_svgs():
    C_SI = "#4A90D9"
    C_OX = "#92D050"
    C_M1 = "#BFBFBF"
    C_GLUE = "#D9D9D9"
    C_GLASS = "#DDEBF7"
    C_PR = "#F49AC1"
    C_LINER = "#FFFF00"
    C_SEED = "#ED7D31"
    C_CU = "#FFC000"
    C_STUD = "#F8CBAD"
    C_SN = "#BFBFBF"
    C_TAPE = "#66CCFF"
    C_BLUE_TXT = "#0000EE"

    def rct(x, y, w, h, fill, sw=1.2, dash=""):
        d = f' stroke-dasharray="{dash}"' if dash else ""
        return f'<rect x="{x:.1f}" y="{y:.1f}" width="{w:.1f}" height="{h:.1f}" fill="{fill}" stroke="#000" stroke-width="{sw}"{d}/>'

    def poly(pts, fill, sw=1.2):
        pts_str = " ".join(f"{px:.1f},{py:.1f}" for px, py in pts)
        return f'<polygon points="{pts_str}" fill="{fill}" stroke="#000" stroke-width="{sw}" stroke-linejoin="miter"/>'

    def txt(x, y, s, sz=10, col="#000", bold=True, rot=0, anchor="middle"):
        fw = "bold" if bold else "normal"
        tf = f' transform="rotate({rot} {x:.1f} {y:.1f})"' if rot else ""
        return f'<text x="{x:.1f}" y="{y:.1f}" text-anchor="{anchor}" dominant-baseline="central" font-size="{sz}" font-weight="{fw}" fill="{col}" font-family="sans-serif"{tf}>{s}</text>'

    def sub_txt(x, y, prefix, sub, suffix, sz=14):
        return (
            f'<text x="{x:.1f}" y="{y:.1f}" text-anchor="middle" font-size="{sz}" font-weight="bold" fill="#000" font-family="sans-serif">'
            f'{prefix}<tspan dy="4" font-size="{int(sz*0.72)}">{sub}</tspan><tspan dy="-4">{suffix}</tspan></text>'
        )

    def timeline_row(y_line, nodes, x1=45, x2=1145, arr_id="pf-arr"):
        p = [f'<line x1="{x1}" y1="{y_line}" x2="{x2}" y2="{y_line}" stroke="#000" stroke-width="2.5" marker-end="url(#{arr_id})"/>']
        for nx, title_html in nodes:
            p.append(title_html)
            p.append(f'<circle cx="{nx}" cy="{y_line}" r="11" fill="#fff" stroke="#000" stroke-width="2"/>')
        return "".join(p)

    def base_stack(cx, y_m1, w=170, has_glass=True):
        x0 = cx - w / 2.0
        s = [
            rct(x0, y_m1, w, 11, C_M1),
            txt(cx, y_m1 + 5.5, "T18-M1", sz=8.5, col="#fff")
        ]
        if has_glass:
            s.extend([
                rct(x0, y_m1 + 11, w, 9, C_GLUE),
                txt(cx, y_m1 + 15.5, "Glue", sz=8, col="#000"),
                rct(x0, y_m1 + 20, w, 11, C_GLASS),
                txt(cx, y_m1 + 25.5, "Glass", sz=8.5, col="#000")
            ])
        return "".join(s)

    def tsv_pillars_ox_si(cx, y_top, top_ox=True, si_etch=True, bot_ox_etch=True, ox_col_txt="#fff", bot_ox_col="#fff", si_col="#fff"):
        x0 = cx - 85.0
        pxs = [x0, x0 + 64.0, x0 + 128.0]
        vxs = [x0 + 42.0, x0 + 106.0]
        y_ox1 = y_top
        y_si = y_top + 14.0
        y_ox2 = y_si + 38.0
        p = []
        if not bot_ox_etch:
            p.append(rct(x0, y_ox2, 170, 13, C_OX))
            p.append(txt(cx, y_ox2 + 6.5, "OX", sz=9.5, col=bot_ox_col))
        else:
            for px in pxs:
                p.append(rct(px, y_ox2, 42, 13, C_OX))
                p.append(txt(px + 21, y_ox2 + 6.5, "OX", sz=9.5, col=bot_ox_col))
        if not si_etch:
            p.append(rct(x0, y_si, 170, 38, C_SI))
            p.append(txt(cx, y_si + 19, "Si", sz=10, col=si_col))
        else:
            for px in pxs:
                p.append(rct(px, y_si, 42, 38, C_SI))
                p.append(txt(px + 21, y_si + 19, "Si", sz=10, col=si_col))
        if top_ox == "full":
            p.append(rct(x0, y_ox1, 170, 14, C_OX))
            p.append(txt(cx, y_ox1 + 7, "OX", sz=9.5, col=ox_col_txt))
        elif top_ox == "pillars":
            for px in pxs:
                p.append(rct(px, y_ox1, 42, 14, C_OX))
                p.append(txt(px + 21, y_ox1 + 7, "OX", sz=9.5, col=ox_col_txt))
        return "".join(p), pxs, vxs, y_ox1, y_si, y_ox2

    def filled_tsv_core(cx, y_top, has_glass=True, over_cu_h=0):
        x0 = cx - 85.0
        pxs = [x0, x0 + 64.0, x0 + 128.0]
        vxs = [x0 + 42.0, x0 + 106.0]
        p = []
        y_lt = y_top
        y_ox1 = y_top + 6.0
        y_si = y_ox1 + 13.0
        y_ox2 = y_si + 40.0
        y_m1 = y_ox2 + 13.0

        p.append(poly([
            (x0, y_lt), (x0 + 45, y_lt), (x0 + 45, y_m1),
            (x0 + 42, y_m1), (x0 + 42, y_ox1), (x0, y_ox1)
        ], C_LINER, sw=1.0))
        p.append(poly([
            (x0 + 61, y_lt), (x0 + 109, y_lt), (x0 + 109, y_m1), (x0 + 106, y_m1),
            (x0 + 106, y_ox1), (x0 + 64, y_ox1), (x0 + 64, y_m1), (x0 + 61, y_m1)
        ], C_LINER, sw=1.0))
        p.append(poly([
            (x0 + 125, y_lt), (x0 + 170, y_lt), (x0 + 170, y_ox1),
            (x0 + 128, y_ox1), (x0 + 128, y_m1), (x0 + 125, y_m1)
        ], C_LINER, sw=1.0))

        for px in pxs:
            p.append(rct(px, y_ox1, 42, 13, C_OX))
            p.append(txt(px + 21, y_ox1 + 6.5, "OX", sz=9, col="#fff"))
            p.append(rct(px, y_si, 42, 40, C_SI))
            p.append(txt(px + 21, y_si + 20, "Si", sz=9.5, col="#fff"))
            p.append(rct(px, y_ox2, 42, 13, C_OX))
            p.append(txt(px + 21, y_ox2 + 6.5, "OX", sz=9, col="#fff"))

        if over_cu_h > 0:
            y_seed_top = y_lt - 2.5
            y_cu_top = y_seed_top - over_cu_h
            p.append(poly([
                (x0, y_seed_top), (x0 + 47, y_seed_top), (x0 + 47, y_m1 - 2.5), (x0 + 59, y_m1 - 2.5),
                (x0 + 59, y_seed_top), (x0 + 111, y_seed_top), (x0 + 111, y_m1 - 2.5), (x0 + 123, y_m1 - 2.5),
                (x0 + 123, y_seed_top), (x0 + 170, y_seed_top),
                (x0 + 170, y_lt), (x0 + 125, y_lt), (x0 + 125, y_m1), (x0 + 109, y_m1),
                (x0 + 109, y_lt), (x0 + 61, y_lt), (x0 + 61, y_m1), (x0 + 45, y_m1),
                (x0 + 45, y_lt), (x0, y_lt)
            ], C_SEED, sw=0.9))
            p.append(poly([
                (x0, y_cu_top), (x0 + 170, y_cu_top), (x0 + 170, y_seed_top),
                (x0 + 123, y_seed_top), (x0 + 123, y_m1 - 2.5), (x0 + 111, y_m1 - 2.5), (x0 + 111, y_seed_top),
                (x0 + 59, y_seed_top), (x0 + 59, y_m1 - 2.5), (x0 + 47, y_m1 - 2.5), (x0 + 47, y_seed_top),
                (x0, y_seed_top)
            ], C_CU, sw=1.1))
            if over_cu_h >= 14:
                p.append(txt(cx, y_cu_top + over_cu_h / 2.0, "TSV Cu (Over)", sz=9.5, col="#000"))
        else:
            for vx in vxs:
                p.append(poly([
                    (vx + 3.0, y_lt), (vx + 5.0, y_lt), (vx + 5.0, y_m1 - 2.2),
                    (vx + 17.0, y_m1 - 2.2), (vx + 17.0, y_lt), (vx + 19.0, y_lt),
                    (vx + 19.0, y_m1), (vx + 3.0, y_m1)
                ], C_SEED, sw=0.8))
                p.append(rct(vx + 5.0, y_lt, 12.0, y_m1 - 2.2 - y_lt, C_CU, sw=1.0))
                p.append(txt(vx + 11.0, y_lt + 36, "TSV Cu", sz=8.5, col="#000", rot=90))

        p.append(base_stack(cx, y_m1, w=170, has_glass=has_glass))
        return "".join(p), pxs, vxs, y_lt, y_m1

    defs = (
        '<defs><marker id="pf-arr" viewBox="0 0 10 10" refX="8" refY="5" markerWidth="5.5" markerHeight="5.5" orient="auto">'
        '<path d="M 0 1 L 10 5 L 0 9 z" fill="#000"/></marker></defs>'
    )

    # 1. W2W Bonding & Grinding (上 Process of Record / 下 Best Known Method)
    xs5 = [145, 370, 595, 820, 1045]
    s1 = [f'<svg viewBox="0 0 1190 560" style="width:100%; min-width:860px; height:auto; display:block;">{defs}']

    s1.append(txt(45, 18, "Process of Record", sz=16, col="#b30000", anchor="start"))
    s1.append(timeline_row(76, [
        (xs5[0], txt(xs5[0], 48, "Wafer Edge Trim", sz=14)),
        (xs5[1], txt(xs5[1], 48, "305 Glue on Wafer", sz=14)),
        (xs5[2], txt(xs5[2], 48, "701 Glue on Glass", sz=14)),
        (xs5[3], txt(xs5[3], 48, "W2W Bonding", sz=14)),
        (xs5[4], txt(xs5[4], 48, "Wafer Grinding &amp; CMP(拋光)", sz=13.5))
    ]))

    cx = xs5[0]
    x0 = cx - 85
    s1.extend([
        rct(x0 + 7, 118, 156, 18, C_M1), txt(cx, 127, "Device (T18-M1)", sz=9.5, col="#000"),
        rct(x0 + 7, 136, 156, 12, C_OX), txt(cx, 142, "OX", sz=9.5, col="#fff"),
        poly([
            (x0 + 7, 148), (x0 + 163, 148), (x0 + 163, 170), (x0 + 170, 170),
            (x0 + 170, 204), (x0, 204), (x0, 170), (x0 + 7, 170)
        ], C_SI),
        txt(cx, 178, "Si", sz=10, col="#fff")
    ])

    for idx, glue_col in [(1, C_BLUE_TXT), (2, "#000")]:
        cx = xs5[idx]
        x0 = cx - 85
        s1.extend([
            poly([
                (x0, 102), (x0 + 170, 102), (x0 + 170, 170), (x0 + 163, 170),
                (x0 + 163, 118), (x0 + 7, 118), (x0 + 7, 170), (x0, 170)
            ], C_GLUE),
            txt(cx, 110, "305 Glue", sz=9.5, col=glue_col),
            rct(x0 + 7, 118, 156, 18, C_M1), txt(cx, 127, "Device (T18-M1)", sz=9.5, col="#000"),
            rct(x0 + 7, 136, 156, 12, C_OX), txt(cx, 142, "OX", sz=9.5, col="#fff"),
            poly([
                (x0 + 7, 148), (x0 + 163, 148), (x0 + 163, 170), (x0 + 170, 170),
                (x0 + 170, 204), (x0, 204), (x0, 170), (x0 + 7, 170)
            ], C_SI),
            txt(cx, 178, "Si", sz=10, col="#fff")
        ])
    cx3 = xs5[2]
    s1.extend([
        rct(cx3 - 85, 224, 170, 16, C_GLUE), txt(cx3, 232, "701 Glue", sz=9.5, col=C_BLUE_TXT),
        rct(cx3 - 85, 240, 170, 16, C_GLASS), txt(cx3, 248, "Glass", sz=9.5, col="#000")
    ])

    cx4 = xs5[3]
    x4 = cx4 - 85
    s1.extend([
        poly([
            (x4, 102), (x4 + 170, 102), (x4 + 170, 134), (x4 + 163, 134),
            (x4 + 163, 156), (x4 + 7, 156), (x4 + 7, 134), (x4, 134)
        ], C_SI),
        txt(cx4, 126, "Si", sz=10, col="#fff"),
        rct(x4 + 7, 156, 156, 12, C_OX), txt(cx4, 162, "OX", sz=9.5, col="#fff"),
        rct(x4 + 7, 168, 156, 18, C_M1), txt(cx4, 177, "Device (T18-M1)", sz=9.5, col="#000"),
        poly([
            (x4, 134), (x4 + 7, 134), (x4 + 7, 186), (x4 + 163, 186),
            (x4 + 163, 134), (x4 + 170, 134), (x4 + 170, 202), (x4, 202)
        ], C_GLUE),
        txt(cx4, 194, "305 Glue", sz=9.5, col=C_BLUE_TXT),
        rct(x4, 202, 170, 15, C_GLUE), txt(cx4, 209.5, "701 Glue", sz=9.5, col=C_BLUE_TXT),
        rct(x4, 217, 170, 16, C_GLASS), txt(cx4, 225, "Glass", sz=9.5, col="#000")
    ])

    cx5 = xs5[4]
    s1.extend([
        rct(cx5 - 85, 122, 170, 34, C_SI), txt(cx5, 139, "Si", sz=10, col="#fff"),
        rct(cx5 - 85, 156, 170, 12, C_OX), txt(cx5, 162, "OX", sz=9.5, col="#fff"),
        base_stack(cx5, 168, w=170, has_glass=True)
    ])

    s1.append('<line x1="45" y1="280" x2="1145" y2="280" stroke="#dee2e6" stroke-width="1.5" stroke-dasharray="6,4"/>')

    s1.append(txt(45, 306, "Best Known Method", sz=16, col="#0b7285", anchor="start"))
    s1.append(timeline_row(364, [
        (xs5[0], txt(xs5[0], 336, "305 Glue on Wafer", sz=14)),
        (xs5[1], txt(xs5[1], 336, "701 Glue on Glass", sz=14)),
        (xs5[2], txt(xs5[2], 336, "W2W Bonding", sz=14)),
        (xs5[3], txt(xs5[3], 336, "Wafer Edge Trim", sz=14)),
        (xs5[4], txt(xs5[4], 336, "Wafer Grinding &amp; CMP(拋光)", sz=13.5))
    ]))

    for idx in [0, 1]:
        cx = xs5[idx]
        x0 = cx - 85
        s1.extend([
            rct(x0, 394, 170, 16, C_GLUE), txt(cx, 402, "305 Glue", sz=9.5, col=C_BLUE_TXT),
            rct(x0, 410, 170, 19, C_M1), txt(cx, 419.5, "Device (T18-M1)", sz=9.5, col="#000"),
            rct(x0, 429, 170, 12, C_OX), txt(cx, 435, "OX", sz=9.5, col="#fff"),
            rct(x0, 441, 170, 38, C_SI), txt(cx, 460, "Si", sz=10, col="#fff")
        ])
    cx2_b = xs5[1]
    s1.extend([
        rct(cx2_b - 85, 506, 170, 16, C_GLUE), txt(cx2_b, 514, "701 Glue", sz=9.5, col=C_BLUE_TXT),
        rct(cx2_b - 85, 522, 170, 16, C_GLASS), txt(cx2_b, 530, "Glass", sz=9.5, col="#000")
    ])

    cx3_b = xs5[2]
    x3_b = cx3_b - 85
    s1.extend([
        rct(x3_b, 394, 170, 36, C_SI), txt(cx3_b, 412, "Si", sz=10, col="#fff"),
        rct(x3_b, 430, 170, 12, C_OX), txt(cx3_b, 436, "OX", sz=9.5, col="#fff"),
        rct(x3_b, 442, 170, 19, C_M1), txt(cx3_b, 451.5, "Device (T18-M1)", sz=9.5, col="#000"),
        rct(x3_b, 461, 170, 15, C_GLUE), txt(cx3_b, 468.5, "305 Glue", sz=9.5, col=C_BLUE_TXT),
        rct(x3_b, 476, 170, 15, C_GLUE), txt(cx3_b, 483.5, "701 Glue", sz=9.5, col=C_BLUE_TXT),
        rct(x3_b, 491, 170, 16, C_GLASS), txt(cx3_b, 499, "Glass", sz=9.5, col="#000")
    ])

    cx4_b = xs5[3]
    x4_b = cx4_b - 85
    s1.extend([
        poly([
            (x4_b + 7, 394), (x4_b + 163, 394), (x4_b + 163, 417), (x4_b + 170, 417),
            (x4_b + 170, 430), (x4_b, 430), (x4_b, 417), (x4_b + 7, 417)
        ], C_SI),
        txt(cx4_b, 412, "Si", sz=10, col="#fff"),
        rct(x4_b, 430, 170, 12, C_OX), txt(cx4_b, 436, "OX", sz=9.5, col="#fff"),
        rct(x4_b, 442, 170, 19, C_M1), txt(cx4_b, 451.5, "Device (T18-M1)", sz=9.5, col="#000"),
        rct(x4_b, 461, 170, 15, C_GLUE), txt(cx4_b, 468.5, "305 Glue", sz=9.5, col=C_BLUE_TXT),
        rct(x4_b, 476, 170, 15, C_GLUE), txt(cx4_b, 483.5, "701 Glue", sz=9.5, col=C_BLUE_TXT),
        rct(x4_b, 491, 170, 16, C_GLASS), txt(cx4_b, 499, "Glass", sz=9.5, col="#000")
    ])

    cx5_b = xs5[4]
    s1.extend([
        rct(cx5_b - 85, 412, 170, 34, C_SI), txt(cx5_b, 429, "Si", sz=10, col="#fff"),
        rct(cx5_b - 85, 446, 170, 12, C_OX), txt(cx5_b, 452, "OX", sz=9.5, col="#fff"),
        base_stack(cx5_b, 458, w=170, has_glass=True)
    ])
    s1.append("</svg>")
    svg_bonding = "".join(s1)

    # 2. TSV Etch Section
    s2 = [f'<svg viewBox="0 0 1190 225" style="width:100%; min-width:860px; height:auto; display:block;">{defs}']
    s2.append(timeline_row(48, [
        (xs5[0], sub_txt(xs5[0], 20, "Top SiO", "2", " CVD")),
        (xs5[1], txt(xs5[1], 20, "LIT Patterning", sz=14)),
        (xs5[2], sub_txt(xs5[2], 20, "Surface SiO", "2", " Etch")),
        (xs5[3], txt(xs5[3], 20, "Bosch Si Etch", sz=14)),
        (xs5[4], sub_txt(xs5[4], 20, "1st BT SiO", "2", " Etch"))
    ]))
    configs_etch = [
        (xs5[0], False, "full", False, False, "#002080", "#fff", "#fff"),
        (xs5[1], True, "full", False, False, "#fff", "#fff", "#fff"),
        (xs5[2], True, "pillars", False, False, "#002080", "#fff", "#fff"),
        (xs5[3], True, "pillars", True, False, "#fff", "#fff", "#002080"),
        (xs5[4], True, "pillars", True, True, "#fff", "#002080", "#fff"),
    ]
    for cx, has_pr, t_ox, s_et, b_et, t_col, b_col, s_col in configs_etch:
        body_svg, pxs, _, y_ox1, _, y_ox2 = tsv_pillars_ox_si(
            cx, 102, top_ox=t_ox, si_etch=s_et, bot_ox_etch=b_et,
            ox_col_txt=t_col, bot_ox_col=b_col, si_col=s_col
        )
        if has_pr:
            for px in pxs:
                s2.append(rct(px, 82, 42, 20, C_PR))
                s2.append(txt(px + 21, 92, "PR", sz=9.5, col="#000"))
        s2.append(body_svg)
        s2.append(base_stack(cx, y_ox2 + 13, w=170, has_glass=True))
    s2.append("</svg>")
    svg_etch = "".join(s2)

    # 3. TSV Cu ECP (連續合併多邊形設計)
    xs4 = [210, 465, 720, 975]
    s3 = [f'<svg viewBox="0 0 1190 235" style="width:100%; min-width:820px; height:auto; display:block;">{defs}']
    n2_lbl = (
        sub_txt(xs4[1], 14, "2nd Bottom SiO", "2", " Etch", sz=13.5).replace('fill="#000"', 'fill="#1c3faa"') +
        txt(xs4[1], 32, "(蝕刻完M1會裸露)", sz=12.5, col="#1c3faa")
    )
    s3.append(timeline_row(56, [
        (xs4[0], sub_txt(xs4[0], 24, "Liner SiO", "2", " CVD")),
        (xs4[1], n2_lbl),
        (xs4[2], txt(xs4[2], 24, "Ti/Cu seed layer", sz=14)),
        (xs4[3], txt(xs4[3], 24, "TSV Cu ECP", sz=14))
    ], x1=90, x2=1110))

    for i, cx in enumerate(xs4):
        x0 = cx - 85.0
        pxs = [x0, x0 + 64.0, x0 + 128.0]
        y_lt, y_ox1, y_si, y_ox2, y_m1 = 88.0, 102.0, 115.0, 153.0, 166.0

        if i == 0:
            y_bot_open = y_m1 - 8.0
            s3.append(poly([
                (x0, y_lt), (x0 + 46, y_lt), (x0 + 46, y_bot_open), (x0 + 60, y_bot_open),
                (x0 + 60, y_lt), (x0 + 110, y_lt), (x0 + 110, y_bot_open), (x0 + 124, y_bot_open),
                (x0 + 124, y_lt), (x0 + 170, y_lt),
                (x0 + 170, y_ox1), (x0 + 128, y_ox1), (x0 + 128, y_m1),
                (x0 + 106, y_m1), (x0 + 106, y_ox1), (x0 + 64, y_ox1), (x0 + 64, y_m1),
                (x0 + 42, y_m1), (x0 + 42, y_ox1), (x0, y_ox1)
            ], C_LINER, sw=1.2))
        else:
            s3.append(poly([
                (x0, y_lt), (x0 + 46, y_lt), (x0 + 46, y_m1),
                (x0 + 42, y_m1), (x0 + 42, y_ox1), (x0, y_ox1)
            ], C_LINER, sw=1.2))
            s3.append(poly([
                (x0 + 60, y_lt), (x0 + 110, y_lt), (x0 + 110, y_m1), (x0 + 106, y_m1),
                (x0 + 106, y_ox1), (x0 + 64, y_ox1), (x0 + 64, y_m1), (x0 + 60, y_m1)
            ], C_LINER, sw=1.2))
            s3.append(poly([
                (x0 + 124, y_lt), (x0 + 170, y_lt), (x0 + 170, y_ox1),
                (x0 + 128, y_ox1), (x0 + 128, y_m1), (x0 + 124, y_m1)
            ], C_LINER, sw=1.2))

        for px in pxs:
            s3.append(txt(px + 21, y_lt + 7, "Liner", sz=9.5, col="#000"))
            s3.append(rct(px, y_ox1, 42, 13, C_OX))
            s3.append(txt(px + 21, y_ox1 + 6.5, "OX", sz=9, col="#fff"))
            s3.append(rct(px, y_si, 42, 38, C_SI))
            s3.append(txt(px + 21, y_si + 19, "Si", sz=9.5, col="#fff"))
            s3.append(rct(px, y_ox2, 42, 13, C_OX))
            s3.append(txt(px + 21, y_ox2 + 6.5, "OX", sz=9, col="#fff"))

        if i == 1:
            s3.append(f'<line x1="{x0+46:.1f}" y1="{y_ox2:.1f}" x2="{x0+60:.1f}" y2="{y_ox2:.1f}" stroke="#0000ff" stroke-width="2" stroke-dasharray="2.5,2"/>')
            s3.append(f'<line x1="{x0+110:.1f}" y1="{y_ox2:.1f}" x2="{x0+124:.1f}" y2="{y_ox2:.1f}" stroke="#0000ff" stroke-width="2" stroke-dasharray="2.5,2"/>')
        elif i in [2, 3]:
            y_sd = y_lt - 2.8
            s3.append(poly([
                (x0, y_sd), (x0 + 48.5, y_sd), (x0 + 48.5, y_m1 - 2.8), (x0 + 57.5, y_m1 - 2.8),
                (x0 + 57.5, y_sd), (x0 + 112.5, y_sd), (x0 + 112.5, y_m1 - 2.8), (x0 + 121.5, y_m1 - 2.8),
                (x0 + 121.5, y_sd), (x0 + 170, y_sd),
                (x0 + 170, y_lt), (x0 + 124, y_lt), (x0 + 124, y_m1), (x0 + 110, y_m1),
                (x0 + 110, y_lt), (x0 + 60, y_lt), (x0 + 60, y_m1), (x0 + 46, y_m1),
                (x0 + 46, y_lt), (x0, y_lt)
            ], C_SEED, sw=1.0))

        if i == 3:
            for vx_cu in [x0 + 48.5, x0 + 112.5]:
                cu_h = (y_m1 - 2.8) - (y_lt - 2.8)
                s3.append(rct(vx_cu, y_lt - 2.8, 9.0, cu_h, C_CU, sw=1.1))
                s3.append(txt(vx_cu + 4.5, y_lt + 37, "TSV Cu", sz=8.5, col="#002080", rot=90))

        s3.append(base_stack(cx, y_m1, w=170, has_glass=True))
    s3.append("</svg>")
    svg_cu_ecp = "".join(s3)

    # 4. T-Pad (原 Cu Pad / RDL)
    s4 = [f'<svg viewBox="0 0 1190 455" style="width:100%; min-width:860px; height:auto; display:block;">{defs}']
    s4.append(timeline_row(44, [
        (xs5[0], txt(xs5[0], 18, "Cu ECP (Over)", sz=14)),
        (xs5[1], txt(xs5[1], 18, "Cu CMP", sz=14)),
        (xs5[2], txt(xs5[2], 18, "RDL Pattern by C4 Mask", sz=13.5)),
        (xs5[3], txt(xs5[3], 18, "Cu Etch", sz=14)),
        (xs5[4], txt(xs5[4], 18, "PR Remove", sz=14))
    ]))
    for i, cx in enumerate(xs5):
        over_h = 16 if i == 0 else (6 if i in [1, 2] else 0)
        core_svg, pxs, vxs, y_lt, _ = filled_tsv_core(cx, 104, has_glass=True, over_cu_h=over_h)
        s4.append(core_svg)
        pads_x = [vxs[0] - 8.0, vxs[1] - 8.0]
        if i == 2:
            for pdx in pads_x:
                s4.append(rct(pdx, 81.5, 38, 14, C_PR))
                s4.append(txt(pdx + 19, 88.5, "PR", sz=9, col="#002080"))
        elif i == 3:
            for pdx in pads_x:
                s4.append(rct(pdx, 101.5, 38, 2.5, C_SEED, sw=0.7))
                s4.append(rct(pdx, 93.5, 38, 8, C_CU))
                s4.append(txt(pdx + 19, 97.5, "Cu", sz=8, col="#002080"))
                s4.append(rct(pdx, 79.5, 38, 14, C_PR))
                s4.append(txt(pdx + 19, 86.5, "PR", sz=9, col="#002080"))
        elif i == 4:
            for pdx in pads_x:
                s4.append(rct(pdx, 101.5, 38, 2.5, C_SEED, sw=0.7))
                s4.append(rct(pdx, 93.5, 38, 8, C_CU))
                s4.append(txt(pdx + 19, 97.5, "Cu", sz=8, col="#002080"))

    s4.append(timeline_row(268, [
        (xs5[0], sub_txt(xs5[0], 242, "SiO", "2", " CVD")),
        (xs5[1], sub_txt(xs5[1], 242, "SiO", "2", " CMP")),
        (xs5[2], sub_txt(xs5[2], 242, "LIT Pattern for SiO", "2", " Etch", sz=13.5)),
        (xs5[3], sub_txt(xs5[3], 242, "SiO", "2", " Etch")),
        (xs5[4], txt(xs5[4], 242, "PR Remove", sz=14))
    ]))
    for i, cx in enumerate(xs5):
        core_svg, pxs, vxs, y_lt, _ = filled_tsv_core(cx, 336, has_glass=True)
        x0 = cx - 85.0
        pads_x = [vxs[0] - 8.0, vxs[1] - 8.0]
        if i == 0:
            s4.append(rct(x0, 306, 170, 30, C_OX))
            s4.append(txt(cx, 316, "OX", sz=9
