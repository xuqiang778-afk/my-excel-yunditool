import streamlit as st
import pandas as pd
import openpyxl
from io import BytesIO
import re

# 设置页面配置
st.set_page_config(page_title="提单生成工具", layout="centered")

st.title("🚢 提单生成与统计工具")
st.markdown("---")

# 1. 侧边栏或顶部：文件上传
st.header("1. 上传文件")
uploaded_source = st.file_uploader("上传信息文档 (Source)", type=["xlsx", "xls"])
uploaded_template = st.file_uploader("上传模板文件 (Template)", type=["xlsx", "xls"])

# 2. 输入信息
st.header("2. 输入信息")
col1, col2 = st.columns(2)
with col1:
    bl_no = st.text_input("提单号 (A列)", placeholder="请输入提单号")
with col2:
    voyage_no = st.text_input("航次号 (J列)", placeholder="请输入航次号")

weight_input = st.text_input("重量 (K列)", placeholder="统一填充值")

# 辅助函数
def clean_currency(x):
    if pd.isna(x): return 0.0
    s = str(x).strip().replace(',', '').replace('¥', '').replace('$', '').replace(' ', '')
    try: return float(s)
    except: return 0.0

# 3. 处理逻辑
if st.button("开始生成并统计", type="primary"):
    if not uploaded_source or not uploaded_template:
        st.error("请先上传两个Excel文件！")
    else:
        try:
            # 读取数据
            df_sheet1 = pd.read_excel(uploaded_source, sheet_name=0)
            try:
                df_sheet2 = pd.read_excel(uploaded_source, sheet_name=1)
            except:
                df_sheet2 = pd.DataFrame()

            # --- 统计部分 ---
            col_ag_idx, col_ah_idx = 32, 33
            total_count, total_weight = 0, 0
            
            if df_sheet1.shape[1] > col_ah_idx:
                df_sheet1.iloc[:, col_ag_idx] = df_sheet1.iloc[:, col_ag_idx].apply(clean_currency)
                total_count = df_sheet1.iloc[:, col_ag_idx].sum()
                df_sheet1.iloc[:, col_ah_idx] = df_sheet1.iloc[:, col_ah_idx].apply(clean_currency)
                total_weight = df_sheet1.iloc[:, col_ah_idx].sum()

            col_q_idx, total_amount = 16, 0
            if not df_sheet2.empty and df_sheet2.shape[1] > col_q_idx:
                df_sheet2.iloc[:, col_q_idx] = df_sheet2.iloc[:, col_q_idx].apply(clean_currency)
                total_amount = df_sheet2.iloc[:, col_q_idx].sum()

            # 显示统计结果
            st.success("统计完成！")
            st.code(f"""工作薄1 AG列 (件数): {total_count:.2f}
工作薄1 AH列 (重量): {total_weight:.2f}
工作薄2 Q列 (金额): {total_amount:.2f}""", language="text")

            # --- 生成文件部分 ---
            wb = openpyxl.load_workbook(uploaded_template)
            ws = wb.active
            
            num_rows = len(df_sheet1)
            for i in range(num_rows):
                current_row = i + 2
                for col in range(1, ws.max_column + 1):
                    cell = ws.cell(row=current_row, column=col)
                    base_cell = ws.cell(row=2, column=col)
                    col_letter = openpyxl.utils.get_column_letter(col)

                    if i > 0: cell.value = base_cell.value

                    if col_letter == 'A': cell.value = bl_no
                    elif col_letter == 'J': cell.value = voyage_no
                    elif col_letter == 'K': cell.value = weight_input
                    elif col_letter == 'C': 
                        val = df_sheet1.iloc[i, 12]
                        cell.value = val if pd.notna(val) else ""
                    elif col_letter == 'D':
                        val = df_sheet1.iloc[i, 6]
                        cell.value = val if pd.notna(val) else ""
                    elif col_letter == 'O':
                        val = df_sheet1.iloc[i, 11]
                        cell.value = val if pd.notna(val) else ""
                    elif col_letter == 'R':
                        val = df_sheet1.iloc[i, 33]
                        cell.value = val if pd.notna(val) else ""

            # 保存到内存流，准备下载
            output = BytesIO()
            wb.save(output)
            output.seek(0)
            
            # 文件名处理
            safe_name = re.sub(r'[<>:"/\\|?*]', '', bl_no.strip())
            file_name = f"{safe_name}.xlsx" if safe_name else "result.xlsx"

            st.download_button(
                label="📥 点击下载生成的文件",
                data=output,
                file_name=file_name,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )

        except Exception as e:
            st.error(f"发生错误: {e}")
