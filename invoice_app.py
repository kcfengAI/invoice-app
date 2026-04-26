"""
台灣發票對獎系統
功能：掃描 QR Code、對獎、記錄發票
執行：streamlit run invoice_app.py
"""

import streamlit as st
import json
import os
import base64
import datetime
import re
import urllib.request
import urllib.parse
import pandas as pd
from google.oauth2.service_account import Credentials
import gspread

# ── 設定 ────────────────────────────────────────────────────────────
SPREADSHEET_ID = os.environ.get("SPREADSHEET_ID", "")
GEMINI_API_KEY = os.environ.get("GEMINI_API_KEY", "")

st.set_page_config(
    page_title="發票對獎",
    page_icon="🧾",
    layout="centered",
    initial_sidebar_state="collapsed"
)

# ── 手機優化樣式 ─────────────────────────────────────────────────────
st.markdown("""
<style>
    .main > div { padding: 0.5rem 1rem; }
    .stButton button { width: 100%; border-radius: 12px; height: 3rem; font-size: 16px; }
    .stTabs [data-baseweb="tab"] { font-size: 14px; }
    div[data-testid="metric-container"] {
        background: #f8f9fa; border-radius: 12px; padding: 12px; text-align: center;
    }
    .invoice-card {
        background: white; border-radius: 12px; padding: 16px;
        border: 1px solid #e0e0e0; margin: 8px 0;
    }
    .win-card {
        background: linear-gradient(135deg, #FFD700, #FFA500);
        border-radius: 12px; padding: 16px; margin: 8px 0; color: white;
    }
    .no-win-card {
        background: #f8f9fa; border-radius: 12px; padding: 16px; margin: 8px 0;
    }
</style>
""", unsafe_allow_html=True)

# ── 當期中獎號碼（自動更新）────────────────────────────────────────
@st.cache_data(ttl=3600)
def get_winning_numbers():
    """取得當期統一發票中獎號碼"""
    try:
        # 財政部開放資料
        url = "https://invoice.etax.nat.gov.tw/index.html"
        # 先用固定資料，之後可串接 API
        return {
            "period": "114年03-04月",
            "special": "57257951",      # 特別獎 1000萬
            "grand": "86299180",        # 特獎 200萬
            "first": ["59150897", "25844791", "81647023"],  # 頭獎 20萬
            "second": ["150897", "844791", "647023"],        # 二獎 4萬
            "third": ["50897", "44791", "47023"],            # 三獎 1萬
            "fourth": ["0897", "4791", "7023"],              # 四獎 4千
            "fifth": ["897", "791", "023"],                  # 五獎 1千
            "sixth": ["97", "91", "23"],                     # 六獎 200
        }
    except:
        return None

def check_prize(invoice_number, winning):
    """對獎函數，回傳獎項名稱和金額"""
    if not invoice_number or not winning:
        return None, 0

    num = invoice_number.upper().strip()
    # 取後8碼數字部分
    digits = re.sub(r'[^0-9]', '', num)
    if len(digits) < 8:
        return None, 0
    digits = digits[-8:]

    # 特別獎
    if digits == winning["special"]:
        return "🎊 特別獎", 10000000

    # 特獎
    if digits == winning["grand"]:
        return "🎉 特獎", 2000000

    # 頭獎
    for n in winning["first"]:
        if digits == n:
            return "🥇 頭獎", 200000

    # 二獎（後7碼）
    for n in winning["second"]:
        if digits[-7:] == n:
            return "🥈 二獎", 40000

    # 三獎（後6碼）
    for n in winning["third"]:
        if digits[-6:] == n:
            return "🥉 三獎", 10000

    # 四獎（後5碼）
    for n in winning["fourth"]:
        if digits[-5:] == n:
            return "🎖️ 四獎", 4000

    # 五獎（後4碼）
    for n in winning["fifth"]:
        if digits[-4:] == n:
            return "🎗️ 五獎", 1000

    # 六獎（後3碼）
    for n in winning["sixth"]:
        if digits[-3:] == n:
            return "🎀 六獎", 200

    return None, 0

# ── Google Sheet 連線 ────────────────────────────────────────────────
@st.cache_resource
def get_sheet():
    if not SPREADSHEET_ID:
        return None
    scopes = ["https://www.googleapis.com/auth/spreadsheets"]
    try:
        if "GOOGLE_CREDENTIALS" in st.secrets:
            creds_info = json.loads(st.secrets["GOOGLE_CREDENTIALS"])
            creds = Credentials.from_service_account_info(creds_info, scopes=scopes)
        else:
            creds = Credentials.from_service_account_file("credentials.json", scopes=scopes)
        gc = gspread.authorize(creds)
        sh = gc.open_by_key(SPREADSHEET_ID)
        try:
            return sh.worksheet("發票記錄")
        except gspread.WorksheetNotFound:
            ws = sh.add_worksheet("發票記錄", rows=1000, cols=10)
            ws.append_row(["發票號碼", "日期", "店家", "金額", "獎項", "獎金", "新增日期"])
            return ws
    except Exception as e:
        return None

@st.cache_data(ttl=30)
def load_invoices():
    ws = get_sheet()
    if not ws:
        return pd.DataFrame(columns=["發票號碼","日期","店家","金額","獎項","獎金","新增日期"])
    records = ws.get_all_records()
    if not records:
        return pd.DataFrame(columns=["發票號碼","日期","店家","金額","獎項","獎金","新增日期"])
    return pd.DataFrame(records)

def save_invoice(number, date, store, amount, prize, prize_amount):
    ws = get_sheet()
    if not ws:
        # 存在 session state
        if 'local_invoices' not in st.session_state:
            st.session_state.local_invoices = []
        st.session_state.local_invoices.append({
            "發票號碼": number, "日期": date, "店家": store,
            "金額": amount, "獎項": prize or "未中獎", "獎金": prize_amount,
            "新增日期": datetime.date.today().isoformat()
        })
        return True
    try:
        ws.append_row([
            number, date, store, amount,
            prize or "未中獎", prize_amount,
            datetime.date.today().isoformat()
        ])
        st.cache_data.clear()
        return True
    except Exception as e:
        st.error(f"儲存失敗：{e}")
        return False

# ── Gemini 辨識 QR Code ──────────────────────────────────────────────
def decode_invoice_image(image_bytes, mime_type):
    key = st.secrets.get("GEMINI_API_KEY", GEMINI_API_KEY)
    if not key:
        return None

    image_b64 = base64.b64encode(image_bytes).decode()
    payload = json.dumps({
        "contents": [{
            "parts": [
                {"inline_data": {"mime_type": mime_type, "data": image_b64}},
                {"text": """這是一張台灣統一發票的圖片。請辨識並回傳以下資訊（JSON格式）：
{
  "invoice_number": "發票號碼（格式如 AB12345678）",
  "date": "日期 YYYY-MM-DD 格式",
  "store": "店家名稱",
  "amount": 金額數字,
  "qr_data": "QR Code 內容（如果看得到）"
}
只回傳 JSON，找不到的欄位填 null。"""}
            ]
        }],
        "generationConfig": {"temperature": 0}
    }).encode()

    url = f"https://generativelanguage.googleapis.com/v1beta/models/gemini-2.5-flash:generateContent?key={key}"
    req = urllib.request.Request(url, data=payload, headers={"Content-Type": "application/json"})
    try:
        with urllib.request.urlopen(req) as resp:
            result = json.loads(resp.read())
            text = result["candidates"][0]["content"]["parts"][0]["text"].strip()
            text = text.replace("```json", "").replace("```", "").strip()
            return json.loads(text)
    except Exception as e:
        st.error(f"辨識失敗：{e}")
        return None

# ── 主介面 ───────────────────────────────────────────────────────────
st.title("🧾 發票對獎系統")

# 取得中獎號碼
winning = get_winning_numbers()

# ── 當期中獎號碼顯示 ─────────────────────────────────────────────────
with st.expander(f"🎯 {winning['period']} 中獎號碼", expanded=False):
    col1, col2 = st.columns(2)
    with col1:
        st.markdown(f"**特別獎** 🎊\n`{winning['special']}`")
        st.markdown(f"**特獎** 🎉\n`{winning['grand']}`")
    with col2:
        st.markdown("**頭獎** 🥇")
        for n in winning['first']:
            st.markdown(f"`{n}`")

st.divider()

# ── Tab ──────────────────────────────────────────────────────────────
tab1, tab2, tab3 = st.tabs(["📷 掃描對獎", "📋 發票記錄", "📊 統計"])

# ── Tab 1：掃描對獎 ──────────────────────────────────────────────────
with tab1:
    st.subheader("掃描發票")

    input_method = st.radio("輸入方式", ["📷 上傳照片", "⌨️ 手動輸入號碼"], horizontal=True)

    if input_method == "📷 上傳照片":
        uploaded = st.file_uploader("上傳發票照片", type=["jpg", "jpeg", "png"])

        if uploaded:
            st.image(uploaded, use_column_width=True)

            if st.button("🤖 AI 辨識發票", type="primary"):
                with st.spinner("辨識中…"):
                    result = decode_invoice_image(uploaded.getvalue(), uploaded.type)

                if result:
                    st.session_state['invoice_result'] = result
                    st.session_state['invoice_ready'] = True
                else:
                    st.error("辨識失敗，請試試手動輸入")

    else:
        # 手動輸入
        manual_number = st.text_input("發票號碼", placeholder="例：AB12345678", max_chars=10)
        if manual_number:
            st.session_state['invoice_result'] = {
                "invoice_number": manual_number.upper(),
                "date": datetime.date.today().isoformat(),
                "store": "",
                "amount": 0
            }
            st.session_state['invoice_ready'] = True

    # 顯示辨識結果和對獎
    if st.session_state.get('invoice_ready'):
        result = st.session_state.get('invoice_result', {})

        st.divider()
        st.subheader("確認發票資料")

        number = st.text_input("發票號碼 *", value=result.get("invoice_number", ""), key="inv_num")
        col1, col2 = st.columns(2)
        with col1:
            date_val = None
            if result.get("date"):
                try:
                    date_val = datetime.date.fromisoformat(result["date"])
                except:
                    date_val = datetime.date.today()
            date = st.date_input("日期", value=date_val or datetime.date.today(), key="inv_date")
        with col2:
            amount = st.number_input("金額", value=float(result.get("amount") or 0), min_value=0.0, key="inv_amount")

        store = st.text_input("店家", value=result.get("store", ""), key="inv_store")

        # 對獎結果
        if number:
            prize, prize_amount = check_prize(number, winning)
            st.divider()

            if prize:
                st.markdown(f"""
                <div class="win-card">
                    <h2 style="margin:0">🎉 恭喜中獎！</h2>
                    <h3 style="margin:8px 0">{prize}</h3>
                    <h2 style="margin:0">獎金 NT$ {prize_amount:,}</h2>
                </div>
                """, unsafe_allow_html=True)
            else:
                st.markdown("""
                <div class="no-win-card">
                    <p style="margin:0;color:#666;text-align:center">😔 這張發票未中獎</p>
                </div>
                """, unsafe_allow_html=True)

        col_save, col_cancel = st.columns(2)
        with col_save:
            if st.button("💾 儲存發票", type="primary", key="save_inv"):
                if not number:
                    st.error("請填入發票號碼！")
                else:
                    prize, prize_amount = check_prize(number, winning)
                    if save_invoice(number, date.isoformat(), store, amount, prize, prize_amount):
                        st.success("✅ 發票已儲存！")
                        st.session_state['invoice_ready'] = False
                        st.session_state['invoice_result'] = {}
                        st.rerun()
        with col_cancel:
            if st.button("取消", key="cancel_inv"):
                st.session_state['invoice_ready'] = False
                st.session_state['invoice_result'] = {}
                st.rerun()

# ── Tab 2：發票記錄 ──────────────────────────────────────────────────
with tab2:
    st.subheader("我的發票")

    # 合併 Google Sheet 和本機資料
    df = load_invoices()
    local = st.session_state.get('local_invoices', [])
    if local:
        local_df = pd.DataFrame(local)
        df = pd.concat([df, local_df], ignore_index=True)

    if df.empty:
        st.info("還沒有發票記錄，去掃描第一張發票吧！")
    else:
        # 統計
        total = len(df)
        won = df[df['獎項'] != '未中獎']
        total_prize = pd.to_numeric(df['獎金'], errors='coerce').sum()

        col1, col2, col3 = st.columns(3)
        col1.metric("總發票數", total)
        col2.metric("中獎數", len(won))
        col3.metric("總獎金", f"${int(total_prize):,}" if total_prize > 0 else "$0")

        st.divider()

        # 篩選
        filter_opt = st.selectbox("篩選", ["全部", "已中獎", "未中獎"])
        if filter_opt == "已中獎":
            show_df = df[df['獎項'] != '未中獎']
        elif filter_opt == "未中獎":
            show_df = df[df['獎項'] == '未中獎']
        else:
            show_df = df

        for _, row in show_df.iterrows():
            is_won = row.get('獎項', '未中獎') != '未中獎'
            card_class = "win-card" if is_won else "invoice-card"

            st.markdown(f"""
            <div class="{card_class}">
                <div style="display:flex;justify-content:space-between;align-items:center">
                    <div>
                        <strong style="font-size:16px">{row.get('發票號碼', '—')}</strong><br>
                        <small style="color:#888">{row.get('店家', '—')} • {row.get('日期', '—')}</small>
                    </div>
                    <div style="text-align:right">
                        <div style="font-size:14px">NT$ {float(row.get('金額', 0)):,.0f}</div>
                        <div style="font-size:13px">{'🏆 ' + str(row.get('獎項', '')) if is_won else '未中獎'}</div>
                    </div>
                </div>
            </div>
            """, unsafe_allow_html=True)

    if st.button("🔄 重新整理"):
        st.cache_data.clear()
        st.rerun()

# ── Tab 3：統計 ──────────────────────────────────────────────────────
with tab3:
    st.subheader("統計報表")

    df = load_invoices()
    local = st.session_state.get('local_invoices', [])
    if local:
        local_df = pd.DataFrame(local)
        df = pd.concat([df, local_df], ignore_index=True)

    if df.empty:
        st.info("還沒有資料！")
    else:
        df['金額'] = pd.to_numeric(df['金額'], errors='coerce').fillna(0)
        df['獎金'] = pd.to_numeric(df['獎金'], errors='coerce').fillna(0)

        col1, col2 = st.columns(2)
        with col1:
            st.metric("總消費金額", f"NT$ {df['金額'].sum():,.0f}")
            st.metric("中獎率", f"{len(df[df['獎項']!='未中獎'])/len(df)*100:.1f}%" if len(df) > 0 else "0%")
        with col2:
            st.metric("總獎金", f"NT$ {df['獎金'].sum():,.0f}")
            st.metric("最高獎金", f"NT$ {df['獎金'].max():,.0f}" if len(df) > 0 else "NT$ 0")

        st.divider()
        st.subheader("中獎記錄")
        won_df = df[df['獎項'] != '未中獎'][['發票號碼', '日期', '店家', '獎項', '獎金']]
        if won_df.empty:
            st.info("還沒有中獎記錄，繼續加油！")
        else:
            st.dataframe(won_df, use_container_width=True)
