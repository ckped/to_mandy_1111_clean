import io
import streamlit as st
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import PatternFill

INDUSTRY_MAP = {
    '軟體╱網路': '數位產業', '電信╱通訊': '數位產業',
    '機械設備製造修配': '製造業', '半導體業': '製造業', '電子零組件': '製造業',
    '金屬相關製造': '製造業', '電腦╱消費性電子製造': '製造業', '光電╱光學': '製造業',
    '運輸工具製造': '製造業', '電力機械設備製造': '製造業', '化學相關製造': '製造業',
    '食品╱飲料╱菸酒╱原料製加工': '製造業', '橡膠╱塑膠製品製造': '製造業',
    '非金屬礦物製品製造': '製造業', '家具╱辦公設備╱裝設╱製造加工': '製造業',
    '其他相關製造': '製造業', '鞋類╱皮革╱紡織製品製造': '製造業',
    '紙製品製造': '製造業', '印刷品相關': '製造業', '育樂用品製造': '製造業',
    '紡織相關': '製造業', '能源資源開採': '製造業', '石油╱煤製品製造': '製造業',
    '人力派遣╱人力仲介': '商業服務業', '批發業': '商業服務業', '顧問╱研發╱設計': '商業服務業',
    '建物裝修╱空調╱水電': '商業服務業', '教育服務': '商業服務業', '零售業': '商業服務業',
    '倉儲╱運輸輔助': '商業服務業', '建築╱土木工程': '商業服務業', '不動產': '商業服務業',
    '建築規劃╱設計': '商業服務業', '餐飲服務': '商業服務業', '貿易': '商業服務業',
    '環境╱衛生╱污染相關': '商業服務業', '政治機構': '商業服務業', '徵信╱保全╱樓管': '商業服務業',
    '社會福利╱協會╱基金': '商業服務業', '住宿服務': '商業服務業', '廣告╱公關╱傳播經紀': '商業服務業',
    '文化創意': '商業服務業', '汽機車維修': '商業服務業', '宗教╱團體╱組織': '商業服務業',
    '廣播電視': '商業服務業', '出版': '商業服務業', '租賃': '商業服務業',
    '婚紗╱攝影╱美髮╱美容': '商業服務業', '農產╱畜牧': '商業服務業', '其他服務相關': '商業服務業',
    '運輸相關': '商業服務業', '會計服務': '商業服務業', '水電╱能源供應': '商業服務業',
    '電影': '商業服務業', '法律服務': '商業服務業', '漁撈╱水產╱養殖': '商業服務業',
    '投資理財': '金融', '金融機構': '金融', '保險': '金融',
    '醫療服務': '健康醫療', '運動╱旅遊╱休閒': '健康醫療', '精密儀器╱醫療器材': '健康醫療',
}

AI_COLS = [
    'AI 應用素養', 'AI 工具應用', 'AI 程式語言應用',
    'AI 模型訓練', 'AI 服務開發',
    'AI應用人才', 'AI開發人才', 'AI研究人才',
]
TALENT_COLS = ['AI應用人才', 'AI開發人才', 'AI研究人才']
YELLOW_FILL = PatternFill(start_color='FFFF00', end_color='FFFF00', fill_type='solid')


def salary_bucket(row):
    if '面議' in str(row.get('薪資', '')):
        return '面議'
    try:
        lower = float(row.get('薪資下限', 0) or 0)
    except (ValueError, TypeError):
        return '面議'
    wan = lower / 10000
    if wan < 2:
        return '< 2萬'
    if wan >= 15:
        return '>= 15萬'
    lo = int(wan)
    return f'{lo}-{lo+1}萬'


def clean_dataframe(df):
    df = df.copy()
    highlighted_cells = set()

    # Step 1: 產業大類
    idx = df.columns.get_loc('產業別')
    df.insert(idx + 1, '產業大類',
              df['產業別'].map(lambda x: INDUSTRY_MAP.get(str(x).strip(), '其他')))

    # Step 2: AI 欄位 是→1 否→0
    for col in AI_COLS:
        if col in df.columns:
            df[col] = df[col].map(
                lambda x: 1 if str(x).strip() == '是' else (0 if str(x).strip() == '否' else x))

    # Step 3: 薪資分桶
    idx = df.columns.get_loc('薪資上限')
    df.insert(idx + 1, '薪資分桶', df.apply(salary_bucket, axis=1))

    # Step 4: AI 人才補值 + 黃色標記
    for i, row in df.iterrows():
        if all(row.get(c, 0) == 0 for c in TALENT_COLS if c in df.columns):
            try:
                lower = float(row.get('薪資下限', 0) or 0)
            except (ValueError, TypeError):
                lower = 0
            if lower < 80000:
                df.at[i, 'AI應用人才'] = 1
                highlighted_cells.add((i, 'AI應用人才'))
            else:
                df.at[i, 'AI開發人才'] = 1
                highlighted_cells.add((i, 'AI開發人才'))

    return df, highlighted_cells


def build_excel(df, highlighted_cells):
    buf = io.BytesIO()
    df.to_excel(buf, index=False, sheet_name='1111_cleaned', engine='openpyxl')
    buf.seek(0)
    wb = load_workbook(buf)
    ws = wb.active
    col_index = {cell.value: cell.column for cell in ws[1]}
    idx_to_row = {df_idx: r for r, df_idx in enumerate(df.index, start=2)}
    for (df_idx, col_name) in highlighted_cells:
        if col_name in col_index and df_idx in idx_to_row:
            ws.cell(row=idx_to_row[df_idx], column=col_index[col_name]).fill = YELLOW_FILL
    out = io.BytesIO()
    wb.save(out)
    out.seek(0)
    return out.read()


# ── Streamlit UI ──────────────────────────────────────────────────────────────
st.set_page_config(page_title='1111 職缺資料清洗工具', layout='wide')
st.title('1111 人力銀行職缺資料清洗工具')
st.caption('上傳 .xlsx，自動執行清洗並以黃色標記補值儲存格。')

uploaded = st.file_uploader('上傳 Excel 檔案（.xlsx）', type=['xlsx'])

if uploaded:
    xl = pd.ExcelFile(uploaded, engine='openpyxl')
    default = xl.sheet_names.index('1111') if '1111' in xl.sheet_names else 0
    sheet = st.selectbox('選擇工作表', xl.sheet_names, index=default)

    if st.button('執行清洗', type='primary'):
        with st.spinner('清洗中...'):
            raw = xl.parse(sheet)
            cleaned, cells = clean_dataframe(raw)

        st.success('清洗完成！')

        c1, c2, c3 = st.columns(3)
        c1.metric('原始筆數', f'{len(raw):,}')
        c2.metric('清洗後筆數', f'{len(cleaned):,}')
        c3.metric('自動補值（黃色）', f'{len(cells):,}')

        col_a, col_b = st.columns(2)
        with col_a:
            st.subheader('產業大類分佈')
            dist = cleaned['產業大類'].value_counts().reset_index()
            dist.columns = ['產業大類', '筆數']
            st.dataframe(dist, hide_index=True, use_container_width=True)
        with col_b:
            st.subheader('薪資分桶分佈')
            order = ['< 2萬'] + [f'{i}-{i+1}萬' for i in range(2, 15)] + ['>= 15萬', '面議']
            sdist = cleaned['薪資分桶'].value_counts().reindex(order, fill_value=0).reset_index()
            sdist.columns = ['薪資分桶', '筆數']
            st.dataframe(sdist[sdist['筆數'] > 0], hide_index=True, use_container_width=True)

        st.subheader('清洗後資料預覽（前 100 筆）')
        st.dataframe(cleaned.head(100), use_container_width=True)

        st.download_button(
            '⬇ 下載清洗後 Excel',
            data=build_excel(cleaned, cells),
            file_name='1111_cleaned.xlsx',
            mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        )
else:
    st.info('請先上傳 Excel 檔案。')
