import streamlit as st
import pandas as pd
import numpy as np
import plotly.express as px
import os
import re
import textwrap

# 頁面配置
st.set_page_config(
    page_title="MCD 已立帳實際出貨分析系統 V3",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded"
)

# 自訂 CSS 樣式 (隱藏透明頂部導覽列，維持一頁式緊湊排版)
st.markdown("""
<style>
    header[data-testid="stHeader"] {
        display: none !important;
    }
    .block-container {
        padding-top: 1rem !important;
        padding-left: 1.5rem !important;
        padding-right: 1.5rem !important;
        padding-bottom: 0.5rem !important;
    }
    .stApp {
        background-color: #ffffff;
    }
    .main-header {
        font-size: 26px;
        font-weight: 700;
        color: #1e293b;
        margin-top: 0px !important;
        margin-bottom: 12px;
        display: flex;
        align-items: center;
        gap: 10px;
    }
    .metric-card {
        background: #ffffff;
        border-radius: 10px;
        padding: 10px 14px;
        box-shadow: 0 1px 3px rgba(0, 0, 0, 0.05);
        border: 1px solid #e2e8f0;
        height: 100%;
    }
    .metric-title {
        font-size: 12px;
        color: #64748b;
        font-weight: 500;
        margin-bottom: 4px;
    }
    .metric-value {
        font-size: 18px;
        font-weight: 700;
        color: #0f172a;
        margin-bottom: 4px;
    }
    .metric-badge {
        display: inline-block;
        background-color: #dbeafe;
        color: #1e40af;
        font-size: 11px;
        font-weight: 600;
        padding: 1px 6px;
        border-radius: 10px;
    }
    .status-badge {
        display: inline-block;
        background-color: #dcfce7;
        color: #166534;
        font-size: 11px;
        font-weight: 700;
        padding: 1px 6px;
        border-radius: 10px;
    }
</style>
""", unsafe_allow_html=True)

# 橫軸標籤自動換行輔助函式 (避免長名稱在橫向顯示時重疊)
def wrap_axis_label(name, width=7):
    s = str(name).strip()
    if len(s) <= width:
        return s
    lines = textwrap.wrap(s, width=width)
    if len(lines) > 3:
        lines = lines[:2] + [lines[2][:width-1] + "…"]
    return "<br>".join(lines)

# 載入與解析已立帳明細資料 (自動相容 .xlsx 與系統匯出 HTML 格式 .xls)
@st.cache_data(ttl=60)
def load_v3_actual_data():
    base_dir = os.path.dirname(os.path.abspath(__file__)) if '__file__' in globals() else '.'
    search_dirs = [base_dir, '.'] if base_dir != '.' else ['.']
    
    detail_files = []
    seen_names = set()
    for d in search_dirs:
        if os.path.exists(d):
            for f in sorted(os.listdir(d)):
                if 'detail' in f.lower() and (f.endswith('.xlsx') or f.endswith('.xls')) and not f.startswith('~$'):
                    if f not in seen_names:
                        seen_names.add(f)
                        detail_files.append(os.path.join(d, f))
    
    if not detail_files:
        st.error("⚠️ 找不到包含 `detail` 的立帳明細 Excel 檔案，請確認檔案已放入專案資料夾。")
        return pd.DataFrame(), "找不到檔案"

    dfs = []
    for f in detail_files:
        try:
            if f.lower().endswith('.xlsx'):
                xls = pd.ExcelFile(f)
                df_temp = pd.DataFrame()
                for sheet in xls.sheet_names:
                    df_candidate = pd.read_excel(f, sheet_name=sheet)
                    if not df_candidate.empty and ('OrderDate' in df_candidate.columns or len(df_candidate.columns) >= 5):
                        df_temp = df_candidate
                        break
                if df_temp.empty:
                    df_temp = pd.read_excel(f, sheet_name=xls.sheet_names[0])
            else:
                tables = pd.read_html(f, encoding='big5', header=0)
                df_temp = tables[0]
            dfs.append(df_temp)
        except Exception as e:
            st.warning(f"讀取檔案 {os.path.basename(f)} 時發生異常：{e}")

    if not dfs:
        return pd.DataFrame(), "檔案讀取失敗"

    df_all = pd.concat(dfs, ignore_index=True)
    df_all.columns = [str(c).strip() for c in df_all.columns]

    required_cols = ['OrderDate', 'Qty', 'NTDAmount', 'CustomerName']
    missing_cols = [c for c in required_cols if c not in df_all.columns]
    if missing_cols:
        return pd.DataFrame(), f"Excel 缺少必要欄位：{missing_cols}（目前欄位：{list(df_all.columns)}）"

    # 清理交易類型並排除指定內部交易
    if 'TransactionName' in df_all.columns:
        df_all['TransactionName_clean'] = df_all['TransactionName'].astype(str).str.strip()
        exclude_list = [
            '同利潤中心同法人買賣-BU內',
            '同利潤中心同法人買賣-SBU內',
            '同利潤中心跨法人買賣-SBU內'
        ]
        df_clean = df_all[~df_all['TransactionName_clean'].isin(exclude_list)].copy()
    else:
        df_clean = df_all.copy()
        df_clean['TransactionName_clean'] = ''

    # 強化日期解析
    raw_dates = df_clean['OrderDate']
    dt_parsed = pd.to_datetime(raw_dates, errors='coerce')
    mask_na = dt_parsed.isna()
    if mask_na.any():
        str_dates = raw_dates[mask_na].astype(str).str.replace(r'\.0$', '', regex=True).str.strip()
        dt_parsed.loc[mask_na] = pd.to_datetime(str_dates, format='%Y%m%d', errors='coerce')

    df_clean['OrderDate_dt'] = dt_parsed
    df_clean['Month'] = df_clean['OrderDate_dt'].dt.strftime('%Y-%m')
    df_clean = df_clean.dropna(subset=['Month'])

    if df_clean.empty:
        return pd.DataFrame(), f"所有資料的 OrderDate 皆無法辨識為有效日期（原始前3筆範例：{raw_dates.head(3).tolist()}）"

    # 清理數值與文字欄位
    df_clean['Qty'] = pd.to_numeric(df_clean['Qty'], errors='coerce').fillna(0)
    df_clean['NTDAmount'] = pd.to_numeric(df_clean['NTDAmount'], errors='coerce').fillna(0)
    df_clean['UnitPrice'] = pd.to_numeric(df_clean.get('UnitPrice', 0), errors='coerce').fillna(0)

    df_clean['CustomerName'] = df_clean['CustomerName'].fillna('未標示客戶').astype(str).str.strip()
    df_clean['EndCustomer'] = df_clean.get('EndCustomer', pd.Series('未標示', index=df_clean.index)).fillna('未標示').astype(str).str.strip()
    df_clean['ProKindCode'] = df_clean.get('ProKindCode', pd.Series('未分類', index=df_clean.index)).fillna('未分類').astype(str).str.strip()
    df_clean['ProKindCode'] = df_clean['ProKindCode'].replace({'nan': '未分類', 'None': '未分類', '': '未分類'})
    df_clean['HHPN'] = df_clean.get('HHPN', pd.Series('', index=df_clean.index)).fillna('').astype(str).str.strip()
    df_clean['CustomerPN'] = df_clean.get('CustomerPN', pd.Series('', index=df_clean.index)).fillna('').astype(str).str.strip()
    df_clean['CurrencyCode'] = df_clean.get('CurrencyCode', pd.Series('', index=df_clean.index)).fillna('').astype(str).str.strip()

    return df_clean, "OK"

df_raw, load_status = load_v3_actual_data()

if df_raw.empty:
    st.markdown('<div class="main-header">📊 MCD 已立帳實際出貨分析系統 V3</div>', unsafe_allow_html=True)
    st.error(f"❌ 無法顯示資料，原因：{load_status}")
    st.info("💡 若您剛剛才放入 Excel 檔案，請按鍵盤 **`C`** 清除快取，再按 **`R`** 重新整理畫面。")
else:
    # 主標題
    st.markdown('<div class="main-header">📊 MCD 已立帳實際出貨分析系統 V3</div>', unsafe_allow_html=True)

    # ---------------- 頂部控制與篩選區 ----------------
    col_ctrl1, col_ctrl2, col_ctrl3, col_ctrl4 = st.columns([2.5, 2.5, 3, 2])
    
    with col_ctrl1:
        cust_options = sorted([x for x in df_raw['CustomerName'].unique() if x and x != "nan"])
        selected_custs = st.multiselect("🏢 選擇客戶：", options=cust_options, default=[], placeholder="預設全部（可複選）")

    with col_ctrl2:
        cat_options = sorted([x for x in df_raw['ProKindCode'].unique() if x and x != "nan"])
        selected_cats = st.multiselect("🏷️ 選擇機種/產品分類：", options=cat_options, default=[], placeholder="預設全部（可複選）")
        
    with col_ctrl3:
        search_pn = st.text_input("🔎 搜尋料號 (HHPN 或 CustomerPN)：", placeholder="請輸入料號關鍵字...")
        
    with col_ctrl4:
        display_mode = st.radio(
            "🔘 顯示視角：",
            ["📦 實際出貨量 (pcs)", "💰 立帳營業額 (NTD)"],
            horizontal=False
        )

    is_revenue_mode = "營業額" in display_mode
    val_col = "NTDAmount" if is_revenue_mode else "Qty"

    # ---------------- 資料過濾 ----------------
    df_filtered = df_raw.copy()
    if selected_custs:
        df_filtered = df_filtered[df_filtered['CustomerName'].isin(selected_custs)]

    if selected_cats:
        df_filtered = df_filtered[df_filtered['ProKindCode'].isin(selected_cats)]
        
    if search_pn:
        mask = (df_filtered['HHPN'].str.contains(search_pn, case=False, na=False)) | \
               (df_filtered['CustomerPN'].str.contains(search_pn, case=False, na=False))
        df_filtered = df_filtered[mask]

    # 統計計算
    available_months = sorted(df_filtered['Month'].unique())
    latest_month = available_months[-1] if available_months else "無資料"
    num_months = len(available_months)

    total_records = len(df_filtered)
    total_val = df_filtered[val_col].sum()
    avg_monthly_val = total_val / num_months if num_months > 0 else 0

    # 區分 H1 (1-6月) 與 H2 (7-12月)
    h1_months = [m for m in available_months if m.endswith(('-01', '-02', '-03', '-04', '-05', '-06'))]
    h2_months = [m for m in available_months if m.endswith(('-07', '-08', '-09', '-10', '-11', '-12'))]

    val_h1 = df_filtered[df_filtered['Month'].isin(h1_months)][val_col].sum()
    val_h2 = df_filtered[df_filtered['Month'].isin(h2_months)][val_col].sum()
    avg_h1 = val_h1 / len(h1_months) if h1_months else 0
    avg_h2 = val_h2 / len(h2_months) if h2_months else 0

    st.markdown("---")

    # ---------------- 頂部 Metrics 卡片展示 ----------------
    unit_str = "NTD" if is_revenue_mode else "pcs"
    fmt_str = "${:,.0f}" if is_revenue_mode else "{:,.0f}"

    m_col1, m_col2, m_col3, m_col4, m_col5 = st.columns([1.6, 2.2, 2.1, 2.1, 2.0])

    with m_col1:
        st.markdown(f'''
        <div class="metric-card">
            <div class="metric-title">有效立帳筆數</div>
            <div class="metric-value">{total_records:,} 筆</div>
            <div class="status-badge">✅ 結算至: {latest_month}</div>
        </div>
        ''', unsafe_allow_html=True)

    with m_col2:
        st.markdown(f'''
        <div class="metric-card">
            <div class="metric-title">累計總{"立帳營業額" if is_revenue_mode else "實際出貨量"} ({num_months}個月)</div>
            <div class="metric-value">{fmt_str.format(total_val)}</div>
            <div class="metric-badge">↑ 月均 {fmt_str.format(avg_monthly_val)}</div>
        </div>
        ''', unsafe_allow_html=True)

    with m_col3:
        st.markdown(f'''
        <div class="metric-card">
            <div class="metric-title">H1 上半年實績 (1-6月)</div>
            <div class="metric-value">{fmt_str.format(val_h1)}</div>
            <div class="metric-badge">↑ 均 {fmt_str.format(avg_h1)}/月</div>
        </div>
        ''', unsafe_allow_html=True)

    with m_col4:
        st.markdown(f'''
        <div class="metric-card">
            <div class="metric-title">H2 下半年累計 ({len(h2_months)}個月)</div>
            <div class="metric-value">{fmt_str.format(val_h2)}</div>
            <div class="metric-badge">↑ 均 {fmt_str.format(avg_h2)}/月</div>
        </div>
        ''', unsafe_allow_html=True)

    # 計算最高單月實績
    monthly_series = df_filtered.groupby('Month')[val_col].sum()
    if not monthly_series.empty:
        peak_mo = monthly_series.idxmax()
        peak_val = monthly_series.max()
    else:
        peak_mo, peak_val = "-", 0

    with m_col5:
        st.markdown(f'''
        <div class="metric-card">
            <div class="metric-title">單月最高實績 ({peak_mo})</div>
            <div class="metric-value">{fmt_str.format(peak_val)}</div>
            <div class="metric-badge">🏆 歷史峰值月份</div>
        </div>
        ''', unsafe_allow_html=True)

    # ---------------- 功能頁籤 ----------------
    tab1, tab2, tab3 = st.tabs(["📈 月度實際走勢圖", "📋 立帳明細數據表", "📊 機種/客戶貢獻度分析"])

    # --- TAB 1: 月度走勢分析 ---
    with tab1:
        st.subheader(f"📈 各月份實際立帳走勢 — [{display_mode}]")
        sums = df_filtered.groupby('Month')[val_col].sum().reset_index()
        sums.columns = ["月份", "數值"]
        
        seen_years = set()
        tick_text_list = []
        for col_name in sums["月份"]:
            yr, mo = col_name.split('-')
            mo_num = int(mo)
            if yr not in seen_years:
                seen_years.add(yr)
                tick_text_list.append(f"{yr}年{mo_num}月")
            else:
                tick_text_list.append(f"{mo_num}月")
        
        fig_line = px.line(
            sums, x="月份", y="數值", text="數值", markers=True,
            title=f"各月份已立帳 [{ '營業額 (NTD)' if is_revenue_mode else '出貨數量 (pcs)' }] 實際走勢"
        )
        fig_line.update_traces(
            texttemplate='%{text:,.0f}', 
            textposition="top center", 
            line_color="#059669", 
            line_width=3,
            marker=dict(size=9, color="#059669")
        )
        
        fig_line.update_layout(
            height=380, 
            yaxis_title=unit_str, 
            xaxis_title="立帳月份", 
            showlegend=False,
            margin=dict(l=20, r=20, t=40, b=20),
            xaxis=dict(
                tickmode='array',
                tickvals=sums["月份"].tolist(),
                ticktext=tick_text_list
            )
        )
        st.plotly_chart(fig_line, use_container_width=True)

    # --- TAB 2: 明細數據表 ---
    with tab2:
        st.subheader(f"📋 有效立帳明細表（已排除指定 SBU/BU 內部買賣）")
        disp_cols = [
            'Month', 'OrderDate', 'CustomerName', 'EndCustomer', 
            'HHPN', 'CustomerPN', 'ProKindCode', 'Qty', 
            'UnitPrice', 'CurrencyCode', 'NTDAmount', 'TransactionName_clean'
        ]
        df_disp = df_filtered[disp_cols].copy()
        df_disp['OrderDate'] = df_filtered['OrderDate_dt'].dt.strftime('%Y-%m-%d') if 'OrderDate_dt' in df_filtered else df_disp['OrderDate']
        df_disp['NTDAmount'] = df_disp['NTDAmount'].round(0)
        
        rename_dict = {
            'Month': '立帳月份',
            'OrderDate': '單據日期',
            'CustomerName': '直接客戶',
            'EndCustomer': '終端客戶',
            'HHPN': '鴻海料號',
            'CustomerPN': '客戶料號',
            'ProKindCode': '機種/產品分類',
            'Qty': '出貨數量',
            'UnitPrice': '單價',
            'CurrencyCode': '幣別',
            'NTDAmount': '台幣立帳金額',
            'TransactionName_clean': '交易類型'
        }
        df_disp = df_disp.rename(columns=rename_dict)
        st.dataframe(df_disp, use_container_width=True, height=450)

    # --- TAB 3: 機種與客戶雙維度貢獻度分析 ---
    with tab3:
        st.subheader(f"📊 機種分類與客戶貢獻度分析 — [{display_mode}]")
        
        c1, c2 = st.columns(2)
        
        with c1:
            st.markdown("#### 🏷️ 1. TOP 10 機種/產品分類實績分布")
            cat_group = df_filtered.groupby("ProKindCode")[val_col].sum().reset_index()
            cat_sorted = cat_group.sort_values(by=val_col, ascending=False).head(10).copy()
            cat_sorted["ShortLabel"] = cat_sorted["ProKindCode"].apply(lambda x: wrap_axis_label(x, width=7))
            
            fig_cat = px.bar(
                cat_sorted, x="ShortLabel", y=val_col, text=val_col,
                color="ProKindCode",
                hover_data={"ProKindCode": True, "ShortLabel": False},
                title=f"TOP 10 機種 [{unit_str}]"
            )
            fig_cat.update_traces(
                texttemplate='%{text:,.0f}', 
                textposition="outside",
                textfont=dict(size=10)
            )
            fig_cat.update_layout(
                height=690, 
                yaxis_title=unit_str, 
                xaxis_title="", 
                showlegend=False,
                margin=dict(l=20, r=20, t=40, b=50),
                xaxis=dict(
                    tickangle=0,
                    tickfont=dict(size=9)
                ),
                yaxis=dict(
                    rangemode="tozero"
                )
            )
            max_cat_y = cat_sorted[val_col].max() if not cat_sorted.empty else 0
            if max_cat_y > 0:
                fig_cat.update_yaxes(range=[0, max_cat_y * 1.12])
            st.plotly_chart(fig_cat, use_container_width=True)

        with c2:
            st.markdown("#### 🏢 2. 近三個月 TOP 10 客戶實績排行")
            recent_3_months = sorted(available_months[-3:]) if len(available_months) >= 3 else sorted(available_months)
            
            if not recent_3_months:
                st.info("目前篩選條件下無月份資料。")
            else:
                for mo in recent_3_months:
                    df_mo = df_filtered[df_filtered['Month'] == mo]
                    cust_group = df_mo.groupby("CustomerName")[val_col].sum().reset_index()
                    cust_sorted = cust_group.sort_values(by=val_col, ascending=False).head(10).copy()
                    cust_sorted["ShortLabel"] = cust_sorted["CustomerName"].apply(lambda x: wrap_axis_label(x, width=7))
                    
                    fig_cust = px.bar(
                        cust_sorted, x="ShortLabel", y=val_col, text=val_col,
                        color="CustomerName",
                        hover_data={"CustomerName": True, "ShortLabel": False},
                        title=f"📅 {mo} TOP 10 客戶 [{unit_str}]"
                    )
                    fig_cust.update_traces(
                        texttemplate='%{text:,.0f}', 
                        textposition="outside",
                        textfont=dict(size=9)
                    )
                    fig_cust.update_layout(
                        height=220,
                        yaxis_title=unit_str,
                        xaxis_title="",
                        showlegend=False,
                        title=dict(font=dict(size=13), y=0.95),
                        margin=dict(l=15, r=15, t=32, b=38),
                        xaxis=dict(
                            tickangle=0,
                            tickfont=dict(size=9)
                        ),
                        yaxis=dict(
                            tickfont=dict(size=9),
                            rangemode="tozero"
                        )
                    )
                    max_y = cust_sorted[val_col].max() if not cust_sorted.empty else 0
                    if max_y > 0:
                        fig_cust.update_yaxes(range=[0, max_y * 1.22])
                    st.plotly_chart(fig_cust, use_container_width=True)