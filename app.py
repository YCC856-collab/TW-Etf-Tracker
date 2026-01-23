import streamlit as st
import pandas as pd
import glob
import os
import re
import google.generativeai as genai
import importlib.metadata

st.set_page_config(page_title="ETF 持股戰情室", layout="wide")
st.title("🚀 ETF 持股明細變動比較")

# 確保 data 資料夾存在
if not os.path.exists("data"):
    os.makedirs("data")

# ==========================================
# 🔑 安全的金鑰處理邏輯
# ==========================================
def get_api_key():
    """優先從 Secrets 讀取，如果沒有則顯示輸入框"""
    api_key = None
    try:
        if "GEMINI_API_KEY" in st.secrets:
            api_key = st.secrets["GEMINI_API_KEY"]
    except Exception:
        pass 

    if not api_key:
        st.sidebar.subheader("🔑 Gemini API 設定")
        api_key = st.sidebar.text_input("輸入 Google API Key (測試用)", type="password", placeholder="AIza...")
        if not api_key:
            st.sidebar.warning("⚠️ 測試模式：請手動輸入 Key")
            
    return api_key

MY_GOOGLE_API_KEY = get_api_key()

# ==========================================
# 0. Gemini AI 設定與函式 (智慧偵測 + 快取版)
# ==========================================
def get_best_available_model(api_key):
    try:
        genai.configure(api_key=api_key)
        available_models = []
        for m in genai.list_models():
            if 'generateContent' in m.supported_generation_methods:
                available_models.append(m.name)
        
        # 優先順序策略
        if 'models/gemini-1.5-flash' in available_models:
            return 'models/gemini-1.5-flash'
        elif 'models/gemini-pro' in available_models:
            return 'models/gemini-pro'
        elif len(available_models) > 0:
            return available_models[0]
        else:
            return None
    except Exception as e:
        return str(e)

def ask_gemini_analysis(ticker, date_new, date_old, added, removed, final_df, cont_buy_3):
    
    api_key = MY_GOOGLE_API_KEY
    if not api_key:
        return "⚠️ 未偵測到 API Key。"
    
    try:
        model_name = get_best_available_model(api_key)
        
        if not model_name or "Exception" in str(model_name) or "Error" in str(model_name):
            return f"❌ 無法偵測可用模型，錯誤: {model_name}"
            
        genai.configure(api_key=api_key)
        model = genai.GenerativeModel(model_name) 

        # 準備資料
        top_buys = final_df.sort_values(by='股數增減', ascending=False).head(5)
        top_buys_str = top_buys[['股票名稱', '昨日股數', '今日股數', '股數增減']].to_string(index=False)
        
        top_sells = final_df.sort_values(by='股數增減', ascending=True).head(5)
        top_sells_str = top_sells[['股票名稱', '昨日股數', '今日股數', '股數增減']].to_string(index=False)
        
        added_list = ", ".join(added['股票名稱'].tolist()) if not added.empty else "無"
        removed_list = ", ".join(removed['股票名稱'].tolist()) if not removed.empty else "無"
        
        cont_buy_list = "無"
        if cont_buy_3 is not None and not cont_buy_3.empty:
            cont_buy_list = cont_buy_3.head(5).to_string(index=False)

        prompt = f"""
        你現在是一位犀利的「台股籌碼分析師」。請根據 {ticker} ETF 從 {date_old} 到 {date_new} 的「持股差異」，寫一篇簡短有力、帶有觀點的解盤分析。

        【關鍵籌碼數據】
        1. 🔥 暴力加碼 (股數增加最多)：
        {top_buys_str}
        
        2. 🩸 震震撼清倉 (股數減少最多)：
        {top_sells_str}
        
        3. 🆕 新增標的：{added_list}
        4. 🗑️ 剔除標的：{removed_list}
        5. 📈 連續 3 日追價：
        {cont_buy_list}

        【分析要求】
        請模仿財經新聞的語氣，直接切入重點。請包含：
        1. **頭條解讀 (One-Liner)**：用一句話總結操作主軸。
        2. **多空對決**：
           - 針對「暴力加碼」的股票，解讀經理人看好什麼產業？
           - 針對「震撼清倉」的股票，解讀經理人看壞什麼？
        3. **特殊亮點**：點評連續追價或新進場股票。

        (請用繁體中文輸出，使用列點和 Emoji，不要有問候語)
        """
        
        with st.spinner(f'🤖 AI ({model_name}) 正在分析中...'):
            response = model.generate_content(prompt)
            return response.text

    except Exception as e:
        return f"❌ AI 分析失敗: {str(e)}"

# ==========================================
# 1. 工具函式
# ==========================================
@st.cache_data
def build_file_catalog(folder_path="data"):
    catalog = []
    files = glob.glob(os.path.join(folder_path, "*.xlsx"))
    
    for file_path in files:
        try:
            filename = os.path.basename(file_path)
            ticker = filename.split('_')[0]
            date_match_file = re.search(r'(\d{8})', filename)
            if date_match_file:
                date_str = date_match_file.group(1)
                date_obj = pd.to_datetime(date_str, format='%Y%m%d')
                catalog.append({"Ticker": ticker, "Date": date_obj, "FilePath": file_path})
        except Exception:
            continue
            
    if not catalog: return pd.DataFrame()
    df = pd.DataFrame(catalog)
    return df.sort_values(by=['Ticker', 'Date'], ascending=[True, False])

@st.cache_data
def get_holdings_data(file_path):
    try:
        df = pd.read_excel(file_path, engine='openpyxl', header=None)
        target_keywords = ["股票代號", "證券代號", "Bond Ticker"]
        
        start_row = None
        for idx, row in df.iterrows():
            row_str = row.astype(str).values
            if any(keyword in str(cell) for cell in row_str for keyword in target_keywords):
                start_row = idx
                break
        
        if start_row is None: return None
            
        df.columns = df.iloc[start_row]
        holdings = df.iloc[start_row+1:].copy()
        
        rename_map = {'證券代號': '股票代號', '證券名稱': '股票名稱', '權重(%)': '持股權重', '權重': '持股權重'}
        holdings = holdings.rename(columns=rename_map)
        
        required_cols = ['股票代號', '股票名稱', '股數', '持股權重']
        for col in required_cols:
            if col not in holdings.columns: holdings[col] = 0

        holdings = holdings[required_cols].dropna(subset=['股票代號'])
        
        holdings['股數'] = pd.to_numeric(holdings['股數'].astype(str).str.replace(',', '', regex=True), errors='coerce').fillna(0)
        holdings['持股權重'] = pd.to_numeric(holdings['持股權重'].astype(str).str.replace('%', '', regex=True), errors='coerce').fillna(0)
        holdings['股票代號'] = holdings['股票代號'].astype(str).str.strip().str.split('.').str[0]
        
        return holdings.set_index('股票代號')
    except Exception:
        return None

def analyze_continuous_buying(df_ticker_files, days=3):
    recent_files = df_ticker_files.head(days)
    if len(recent_files) < days: return None, f"資料不足 {days} 天"
    
    merged_shares = pd.DataFrame()
    for _, row in recent_files.iterrows():
        date_str = row['Date'].strftime('%Y-%m-%d')
        df = get_holdings_data(row['FilePath'])
        if df is not None:
            if merged_shares.empty:
                merged_shares = df[['股票名稱', '股數']].rename(columns={'股數': date_str})
            else:
                temp_df = df[['股數']].rename(columns={'股數': date_str})
                merged_shares = merged_shares.join(temp_df, how='outer')
    
    merged_shares = merged_shares.fillna(0)
    date_cols = merged_shares.columns[1:]
    is_continuous = pd.Series([True] * len(merged_shares), index=merged_shares.index)
    
    for i in range(len(date_cols) - 1):
        condition = merged_shares[date_cols[i]] > merged_shares[date_cols[i+1]]
        is_continuous = is_continuous & condition
        
    result_stocks = merged_shares[is_continuous].copy()
    if not result_stocks.empty:
        result_stocks['總增量'] = result_stocks[date_cols[0]] - result_stocks[date_cols[-1]]
        result_stocks = result_stocks.sort_values(by='總增量', ascending=False)
        return result_stocks[['股票名稱', date_cols[0], '總增量']], None
    else:
        return pd.DataFrame(), None

def analyze_etf_full(ticker, date_new_str, date_old_str, df_ticker_files):
    path_new = df_ticker_files[df_ticker_files['Date'] == pd.Timestamp(date_new_str)].iloc[0]['FilePath']
    path_old = df_ticker_files[df_ticker_files['Date'] == pd.Timestamp(date_old_str)].iloc[0]['FilePath']
    
    df_new = get_holdings_data(path_new)
    df_old = get_holdings_data(path_old)
    
    final_df, added, removed = None, None, None
    
    if df_new is not None and df_old is not None:
        merged = df_new.join(df_old, lsuffix='_新', rsuffix='_舊', how='outer')
        merged['股票名稱'] = merged['股票名稱_新'].combine_first(merged['股票名稱_舊'])
        cols_to_fill = ['股數_新', '持股權重_新', '股數_舊', '持股權重_舊']
        merged[cols_to_fill] = merged[cols_to_fill].fillna(0)
        
        merged['權重變化(%)'] = merged['持股權重_新'] - merged['持股權重_舊']
        merged['股數變化'] = merged['股數_新'] - merged['股數_舊']
        
        final_df = merged[['股票名稱', '持股權重_新', '權重變化(%)', '股數_舊', '股數_新', '股數變化']].sort_values(by='權重變化(%)', ascending=False)
        final_df.columns = ['股票名稱', f'權重 ({date_new_str})', '權重增減', '昨日股數', '今日股數', '股數增減']
        
        added = merged[(merged['股數_舊'] == 0) & (merged['股數_新'] > 0)].copy()
        removed = merged[(merged['股數_舊'] > 0) & (merged['股數_新'] == 0)].copy()

    cont_buy_3, msg_3 = analyze_continuous_buying(df_ticker_files, days=3)
    cont_buy_5, msg_5 = analyze_continuous_buying(df_ticker_files, days=5)

    return final_df, added, removed, cont_buy_3, cont_buy_5

def highlight_change(val):
    color = 'red' if val < 0 else 'green' if val > 0 else 'black'
    return f'color: {color}'

# ==========================================
# 2. 側邊欄 UI
# ==========================================
st.sidebar.title("🎛️ 控制面板")
try:
    pkg_version = importlib.metadata.version("google-generativeai")
    st.sidebar.caption(f"🤖 AI 套件版本: {pkg_version}")
except:
    pass

st.sidebar.subheader("📤 上傳每日新數據")
uploaded_files = st.sidebar.file_uploader("拖曳 Excel 檔案到這裡", type=['xlsx'], accept_multiple_files=True)

if uploaded_files:
    saved_count = 0
    for uploaded_file in uploaded_files:
        save_path = os.path.join("data", uploaded_file.name)
        with open(save_path, "wb") as f:
            f.write(uploaded_file.getbuffer())
        saved_count += 1
    st.sidebar.success(f"已儲存 {saved_count} 個檔案！")
    st.cache_data.clear()

st.sidebar.markdown("---")

df_catalog = build_file_catalog()

if df_catalog.empty:
    st.warning("⚠️ 目前無資料，請先上傳檔案。")
    st.stop()

tickers = df_catalog['Ticker'].unique()
user_selections = {}

st.sidebar.subheader("📅 比較區間設定")
for ticker in tickers:
    with st.sidebar.expander(f"📌 {ticker} 設定", expanded=True):
        df_this_ticker = df_catalog[df_catalog['Ticker'] == ticker]
        dates = df_this_ticker['Date'].dt.strftime('%Y-%m-%d').tolist()
        
        if len(dates) < 2:
            st.warning("資料不足")
            user_selections[ticker] = None
        else:
            d_new = st.selectbox("新日期", dates, index=0, key=f"new_{ticker}")
            d_old = st.selectbox("舊日期", dates, index=1, key=f"old_{ticker}")
            user_selections[ticker] = (d_new, d_old, df_this_ticker)

# ==========================================
# 3. 主畫面
# ==========================================
if not tickers.size > 0:
    st.stop()

tabs = st.tabs([f"📊 {t}" for t in tickers])

for i, ticker in enumerate(tickers):
    with tabs[i]:
        selection = user_selections.get(ticker)
        
        if selection is None:
            st.info("資料不足。")
            continue
            
        date_new, date_old, df_files = selection
        
        st.subheader(f"{ticker} 持股變動分析")
        st.caption(f"📅 比較區間：**{date_old}** vs **{date_new}**")
        
        final_df, added, removed, cont_buy_3, cont_buy_5 = analyze_etf_full(ticker, date_new, date_old, df_files)
        
        if final_df is not None:
            # --- AI 分析區塊 (新增: 快取 + 深色模式) ---
            st.markdown("### 🤖 Gemini 籌碼解盤")
            
            # 建立一個唯一的快取 Key，包含 ETF 代號和兩個日期
            # 這樣如果換了日期，就會被視為新的請求
            analysis_key = f"analysis_{ticker}_{date_new}_{date_old}"
            
            # 按鈕觸發
            if st.button(f"✨ 請 AI 分析 {ticker} 差異", key=f"ai_btn_{ticker}"):
                ai_result = ask_gemini_analysis(
                    ticker, date_new, date_old, 
                    added, removed, final_df, cont_buy_3
                )
                # 存入快取
                st.session_state[analysis_key] = ai_result
            
            # 檢查快取中是否有資料，有就顯示 (這樣切換分頁也不會消失)
            if analysis_key in st.session_state:
                # 使用深色背景 (#262730) 和白色文字 (#ffffff)
                st.markdown(f"""
                <div style="background-color: #262730; padding: 20px; border-radius: 10px; color: #ffffff; border: 1px solid #444;">
                    {st.session_state[analysis_key]}
                </div>
                """, unsafe_allow_html=True)
                
            st.divider()

            # --- A. 摘要區 ---
            col1, col2 = st.columns(2)
            with col1:
                st.success(f"🔥 新增成分股 ({len(added)})")
                if not added.empty:
                    show_add = added[['股票名稱', '權重變化(%)', '股數_新']].rename(columns={'權重變化(%)': '權重變化', '股數_新': '目前股數'})
                    st.dataframe(show_add.style.format({'權重變化': '{:+.2f}%', '目前股數': '{:,.0f}'}), use_container_width=True, hide_index=True)
                else:
                    st.caption("無變動")

            with col2:
                st.error(f"🗑️ 剔除成分股 ({len(removed)})")
                if not removed.empty:
                    show_rem = removed[['股票名稱', '權重變化(%)', '股數_新']].rename(columns={'權重變化(%)': '權重變化', '股數_新': '剩餘股數'})
                    st.dataframe(show_rem.style.format({'權重變化': '{:+.2f}%', '剩餘股數': '{:,.0f}'}), use_container_width=True, hide_index=True)
                else:
                    st.caption("無變動")

            st.divider()

            # --- B. 連續買進 ---
            st.subheader("🚀 連續買進強勢股")
            col_trend3, col_trend5 = st.columns(2)
            
            with col_trend3:
                st.info("📈 近 3 日連續買進 (股數遞增)")
                if cont_buy_3 is not None and not cont_buy_3.empty:
                    st.dataframe(cont_buy_3.style.format({'總增量': '{:+,.0f}'}), use_container_width=True, hide_index=True)
                else:
                    st.caption("無符合條件個股")
                    
            with col_trend5:
                st.warning("🔥 近 5 日連續買進 (股數遞增)")
                if cont_buy_5 is not None and not cont_buy_5.empty:
                    st.dataframe(cont_buy_5.style.format({'總增量': '{:+,.0f}'}), use_container_width=True, hide_index=True)
                else:
                    st.caption("無符合條件個股")

            st.divider()

            # --- C. 詳細總表 ---
            st.write("📋 **詳細持股權重與股數變化 (含昨日vs今日對比)**")
            st.dataframe(
                final_df.style.format({
                    f'權重 ({date_new})': '{:.2f}%', 
                    '權重增減': '{:+.2f}%', 
                    '昨日股數': '{:,.0f}',
                    '今日股數': '{:,.0f}',
                    '股數增減': '{:+,.0f}'
                })
                .map(highlight_change, subset=['權重增減', '股數增減']),
                use_container_width=True, height=600
            )
        else:
            st.error(f"分析失敗，請檢查 {ticker} 的 Excel 檔案。")