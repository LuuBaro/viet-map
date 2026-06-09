
import time
import json
import re
from typing import Any, Dict, Optional, Tuple

import pandas as pd
import requests
import streamlit as st


# =============================================
# VietMap Migrate Address v3 (old <-> new) Excel
# =============================================
# Docs endpoint (GET):
#   https://maps.vietmap.vn/api/migrate-address/v3?apikey=...&text=...&focus=lat,lon&migrate_type=1
#
# migrate_type:
#   1 = old -> new
#   2 = new -> old (requires focus)
#
# This app:
# 1) Upload Excel
# 2) Select address column (text), lat col, lon col
# 3) Call migrate v3 per row with apikey, text, focus
# 4) Write output columns + keep raw JSON for audit
# 5) Export Excel with 'unmatched' for failures


def normalize_text(s: str) -> str:
    s = str(s or "").strip()
    s = re.sub(r"\s+", " ", s)
    # keep it light; don't destroy meaning
    return s.strip()


def extract_from_migrate_v3(resp_json: Dict[str, Any]) -> Dict[str, Any]:
    """
    Response shape from docs:
      {
        "address": "...",
        "name": "...",
        "display": "...",
        "boundaries":[
           {"type":2,... ward},
           {"type":1,... district (optional in new format)},
           {"type":0,... city}
        ]
      }
    """
    out = {
        "new_full_address": None,
        "new_display": None,
        "new_name": None,
        "new_province": None,
        "new_district": None,
        "new_ward": None,
        "api_error": None,
    }

    out["new_full_address"] = resp_json.get("address")
    out["new_display"] = resp_json.get("display")
    out["new_name"] = resp_json.get("name")

    boundaries = resp_json.get("boundaries")
    if isinstance(boundaries, list):
        for b in boundaries:
            if not isinstance(b, dict):
                continue
            t = b.get("type")
            full_name = b.get("full_name") or b.get("name")
            if t == 0:  # city
                out["new_province"] = full_name
            elif t == 1:  # district
                out["new_district"] = full_name
            elif t == 2:  # ward
                out["new_ward"] = full_name

    return out


def call_migrate_v3(apikey: str, text_addr: str, focus: Optional[str], migrate_type: int) -> Tuple[Optional[Dict[str, Any]], Optional[str]]:
    url = "https://maps.vietmap.vn/api/migrate-address/v3"
    params = {
        "apikey": apikey,
        "text": text_addr,
        "migrate_type": int(migrate_type),
    }
    if focus:
        params["focus"] = focus

    try:
        r = requests.get(url, params=params, timeout=25)
        if r.status_code != 200:
            return None, f"HTTP {r.status_code}: {r.text[:300]}"
        try:
            return r.json(), None
        except Exception:
            return None, f"Non-JSON response: {r.text[:300]}"
    except Exception as e:
        return None, str(e)


# -------------------------------
# Streamlit UI
# -------------------------------
st.set_page_config(page_title="VietMap Migrate Address v3 (Excel)", layout="wide")
st.title("🧭 VietMap Migrate Address v3 → Excel (địa chỉ cũ ↔ địa chỉ mới)")

st.info(
    "Dùng API chính thức migrate-address/v3 (GET). "
    "Bạn upload Excel (Google Maps), chọn cột Địa chỉ + Vĩ độ/Kinh độ để gửi focus=lat,lon giúp map chính xác."
)

with st.sidebar:
    st.header("API")
    apikey = st.text_input("VietMap apikey", type="password")

    migrate_type = st.selectbox(
        "migrate_type",
        options=[1, 2],
        index=0,
        help="1: old -> new | 2: new -> old (cần focus)"
    )

    st.subheader("Tốc độ & Retry")
    delay = st.number_input("Delay giữa request (giây)", min_value=0.0, max_value=5.0, value=0.4, step=0.1)
    max_retries = st.number_input("Số lần retry khi lỗi", min_value=0, max_value=6, value=4, step=1)

    st.subheader("Xuất file")
    out_filename = st.text_input("Tên file output", value="vietmap_migrate_v3.xlsx")


uploaded = st.file_uploader("Upload Excel (.xlsx)", type=["xlsx"])
if uploaded is None:
    st.stop()

try:
    df = pd.read_excel(uploaded)
except Exception as e:
    st.error(f"Không đọc được file Excel: {e}")
    st.stop()

st.write("✅ Đã đọc file:", df.shape[0], "dòng,", df.shape[1], "cột")
st.dataframe(df.head(20), use_container_width=True)

address_col = st.selectbox("Chọn cột chứa địa chỉ (text)", options=list(df.columns))
lat_col = st.selectbox("Chọn cột Vĩ độ (lat)", options=list(df.columns))
lon_col = st.selectbox("Chọn cột Kinh độ (lon)", options=list(df.columns))

run = st.button("🚀 Chạy migrate v3")
if not run:
    st.stop()

if not apikey:
    st.error("Bạn cần nhập apikey.")
    st.stop()

# Output columns (keep old columns intact)
new_cols = [
    "addr_original",
    "addr_normalized",
    "focus_latlon",
    "new_full_address",
    "new_display",
    "new_name",
    "new_province",
    "new_district",
    "new_ward",
    "api_error",
    "api_raw_json",
]
for c in new_cols:
    if c not in df.columns:
        df[c] = None

total = len(df)
progress = st.progress(0)
status_area = st.empty()

ok = 0
fail = 0

for i in range(total):
    addr = df.at[i, address_col]
    addr_str = "" if pd.isna(addr) else str(addr).strip()
    df.at[i, "addr_original"] = addr_str
    df.at[i, "addr_normalized"] = normalize_text(addr_str)

    # focus
    focus = None
    try:
        lat_f = float(df.at[i, lat_col])
        lon_f = float(df.at[i, lon_col])
        focus = f"{lat_f},{lon_f}"
        df.at[i, "focus_latlon"] = focus
    except Exception:
        # focus is optional for migrate_type=1; required for type=2
        df.at[i, "focus_latlon"] = None
        if int(migrate_type) == 2:
            df.at[i, "api_error"] = "Missing/invalid focus lat/lon (required for migrate_type=2)"
            fail += 1
            progress.progress((i + 1) / total)
            continue

    if not addr_str:
        df.at[i, "api_error"] = "Empty address"
        fail += 1
        progress.progress((i + 1) / total)
        continue

    last_err = None
    resp_json = None

    for attempt in range(int(max_retries) + 1):
        resp_json, err = call_migrate_v3(apikey, df.at[i, "addr_normalized"], focus, int(migrate_type))
        if err is None and resp_json is not None:
            last_err = None
            break

        last_err = err

        # If rate-limited, try longer cooldown
        if isinstance(err, str) and "HTTP 429" in err:
            time.sleep(max(1.0, delay * 3))
        else:
            time.sleep(min(2.0, delay + 0.4 * attempt))

    if resp_json is None:
        df.at[i, "api_error"] = last_err or "Unknown error"
        fail += 1
    else:
        extracted = extract_from_migrate_v3(resp_json)
        df.at[i, "new_full_address"] = extracted.get("new_full_address")
        df.at[i, "new_display"] = extracted.get("new_display")
        df.at[i, "new_name"] = extracted.get("new_name")
        df.at[i, "new_province"] = extracted.get("new_province")
        df.at[i, "new_district"] = extracted.get("new_district")
        df.at[i, "new_ward"] = extracted.get("new_ward")
        df.at[i, "api_raw_json"] = json.dumps(resp_json, ensure_ascii=False)
        df.at[i, "api_error"] = None
        ok += 1

    if delay > 0:
        time.sleep(delay)

    if (i + 1) % 10 == 0 or (i + 1) == total:
        status_area.write(f"Đang chạy: {i+1}/{total} | ✅ {ok} | ❌ {fail}")
    progress.progress((i + 1) / total)

st.success(f"Hoàn tất! ✅ {ok} | ❌ {fail}")
st.dataframe(df.head(50), use_container_width=True)

# Export Excel
import io
buf = io.BytesIO()
with pd.ExcelWriter(buf, engine="openpyxl") as writer:
    df.to_excel(writer, index=False, sheet_name="migrated")
    unmatched = df[df["api_error"].notna()]
    if len(unmatched) > 0:
        unmatched.to_excel(writer, index=False, sheet_name="unmatched")
buf.seek(0)

st.download_button(
    "⬇️ Tải Excel kết quả",
    data=buf,
    file_name=out_filename,
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
)
