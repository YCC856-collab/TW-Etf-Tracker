import streamlit as st
import pandas as pd
import glob
import os
import re
import google.generativeai as genai

st.set_page_config(page_title="ETF 持股戰情室", layout="wide")
st.title("🚀 ETF 持股明細變動比較")

# 確保 data 資料夾存在
if not os.path.exists("data"):
    os.makedirs("data")

# ==========================================
# 0. Gemini AI 設定與函式
# ==========================================
def ask_gemini_analysis(api_key, ticker, date_new, date_old, added, removed, final_df, cont_buy_3):
    """將整理好的數據餵給 Gemini 進行分析"""
    if not api_key:
        return "⚠️ 請先在左側輸入 Google Gemini API Key 才能使用 AI 分析功能。"
    
    try:
        genai.configure(api_key=api_key)
        model = genai.GenerativeModel('gemini-1.5-flash') # 使用輕量快速模型

        # 1. 整理數據成文字 Prompt
        # 只取權重變化最大的前 10 名和後 10 名，避免 Token 爆掉
        top_changes = final_df.head(10).to_string(index=False)
        bottom_changes = final_df.tail(10).to_string(index=False)
        
        # 新增與剔除名單
        added_list = ", ".join(added['股票名稱'].tolist()) if not added.empty else "無"
        removed_list = ", ".join(removed['股票名稱'].tolist()) if not removed.empty else "無"
        
        # 連續買進名單
        cont_buy_list = ""
        if cont_buy_3 is not None and not cont_buy_3.empty:
            cont_buy_list = cont_buy_3.head(5).to_string(index=False)
        else:
            cont_buy_list = "無顯著連續買進個股"

        prompt = f"""
        你是一位專業的 ETF 基金經理人分析師。請根據以下數據，分析 {ticker} ETF 在 {date_old} 到 {date_new} 期間的持股變動策略。

        【數據摘要】
        1. 新增成分股：{added_list}
        2. 剔除成分股：{removed_list}
        3. 連續 3 日以上買進強勢股 (前 5 名)：
        {cont_buy_list}
        
        4. 權重增加最多的前 10 檔股票 (表格含權重變化與股數增減)：
        {top_changes}
        
        5. 權重減少最多的前 10 檔股票：
        {bottom_changes}

        【你的任務】
        請用繁體中文，列點給出約 300 字的專業簡評，包含：
        - **換股邏輯分析**：經理人這次主要加碼哪個產業？減碼哪個產業？
        - **重點個股點評**：針對連續買進或大舉加碼的個股做簡單點評。
        - **操作風格解讀**：這次調整偏向積極攻擊還是防守？
        
        (請直接給出分析結果，不需要開頭問候語)
        """
        
        with st.spinner('🤖 Gemini 正在閱讀財報並撰寫分析中...'):
            response = model.generate_content(prompt)
            return response.text

    except Exception as e:
        return f"❌ AI 分析失敗: {str(e)}"

# ==========================================
# 1. 工具函式：目錄建立與讀取
# ==========================================
@st.cache_data
def build_file_catalog(folder_path="data"):
    catalog = []
    files = glob.glob(os.path.join(folder_path, "*.xlsx"))
    
    for file_path in files:
        try:
            filename = os.path.basename(file_path)
            ticker = filename.split('_')[0]
            date_obj = None
            
            # 方法 A: 檔名優先
            date_match_file = re.search(r'(\d{8})', filename)
            if date_match_file:
                date_str = date_match_file.group(1)
                date_obj = pd.to_datetime(date_str, format='%Y%m%d')
            
            # 方法 B: 讀不到檔名才去讀 Excel
            if date_obj is None:
                try:
                    df_header = pd.read_excel(file_path, engine='openpyxl', header=None, nrows=5)
                    for i in range(5):
                        row_str = str(df_header.iloc[i, 0])
                        date_match = re.search(r'(\d{2,3})/(\d{1,2})/(\d{1,2})', row_str)
                        if date_match:
                            roc_year, month, day = date_match.groups()
                            ad_year = int(roc_year) + 1911
                            date_obj = pd.Timestamp(f"{ad_year}-{month}-{day}")
                            break
                except:
                    pass

            if date_obj is not None:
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
        holdings['股票代號'] = holdings['股票代號'].astype(str).str.split('.').str[0]
        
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
        
        final_df = merged[['股票名稱', '持股權重_新', '權重變化(%)', '股數_新', '股數變化']].sort_values(by='持股權重_新', ascending=False)
        final_df.columns = ['股票名稱', f'權重 ({date_new_str})', '權重增減', '剩餘股數', '股數增減']
        
        added = merged[merged['持股權重_舊'] == 0].copy()
        removed = merged[merged['持股權重_新'] == 0].copy()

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

# --- API KEY 輸入區 ---
st.sidebar.subheader("🔑 Gemini API 設定")
api_key = st.sidebar.text_input("請輸入 Google API Key", type="password", placeholder="AIzaSy...")
st.sidebar.markdown("[👉 取得免費 API Key](https://aistudio.google.com/app/apikey)")
st.sidebar.markdown("---")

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
            # --- 0. AI 分析區塊 (新增) ---
            st.markdown("### 🤖 Gemini 智能解盤")
            if st.button(f"✨ 請 AI 分析 {ticker} 今日變動", key=f"ai_btn_{ticker}"):
                ai_result = ask_gemini_analysis(
                    api_key, ticker, date_new, date_old, 
                    added, removed, final_df, cont_buy_3
                )
                st.markdown(f"""
                <div style="background-color: #f0f2f6; padding: 20px; border-radius: 10px; color: #333;">
                    {ai_result}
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
            with col2:
                st.error(f"🗑️ 剔除成分股 ({len(removed)})")
                if not removed.empty:
                    show_rem = removed[['股票名稱', '權重變化(%)', '股數_新']].rename(columns={'權重變化(%)': '權重變化', '股數_新': '剩餘股數'})
                    st.dataframe(show_rem.style.format({'權重變化': '{:+.2f}%', '剩餘股數': '{:,.0f}'}), use_container_width=True, hide_index=True)

            st.divider()

            # --- B. 連續買進強勢股 ---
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
            st.write("📋 **詳細持股權重與股數變化**")
            st.dataframe(
                final_df.style.format({f'權重 ({date_new})': '{:.2f}%', '權重增減': '{:+.2f}%', '剩餘股數': '{:,.0f}', '股數增減': '{:+,.0f}'})
                .map(highlight_change, subset=['權重增減', '股數增減']),
                use_container_width=True, height=600
            )
        else:
            st.error(f"分析失敗，請檢查 {ticker} 的 Excel 檔案。")