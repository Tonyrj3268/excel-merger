import streamlit as st
import pandas as pd
import os
import tempfile
from pathlib import Path
import plotly.express as px
import plotly.graph_objects as go
from io import BytesIO
import base64

# 頁面配置
st.set_page_config(
    page_title="Excel 合併工具",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="collapsed",
)

# 自定義 CSS 樣式
st.markdown(
    """
<style>
    .main-header {
        font-size: 2.5rem;
        font-weight: bold;
        color: #1f77b4;
        text-align: center;
        margin-bottom: 1.5rem;
        text-shadow: 2px 2px 4px rgba(0,0,0,0.1);
    }
    .feature-box {
        background-color: #f0f2f6;
        padding: 1rem;
        border-radius: 10px;
        border-left: 4px solid #1f77b4;
        margin: 1rem 0;
    }
    .success-box {
        background-color: #d4edda;
        padding: 1rem;
        border-radius: 10px;
        border-left: 4px solid #28a745;
        margin: 1rem 0;
    }
    .warning-box {
        background-color: #fff3cd;
        padding: 1rem;
        border-radius: 10px;
        border-left: 4px solid #ffc107;
        margin: 1rem 0;
    }
</style>
""",
    unsafe_allow_html=True,
)


def main():
    # 主標題
    st.markdown(
        '<h1 class="main-header">📊 Excel 合併工具</h1>', unsafe_allow_html=True
    )

    # 文件上傳區域
    uploaded_files = st.file_uploader(
        "選擇 Excel 文件（可多選）", type=["xlsx", "xls"], accept_multiple_files=True
    )

    if uploaded_files:
        st.success(f"✅ 已上傳 {len(uploaded_files)} 個文件")

        # 合併按鈕
        if st.button("🚀 合併 Excel 文件", type="primary", use_container_width=True):
            with st.spinner("正在合併..."):
                try:
                    merged_file = merge_excel_files(uploaded_files)

                    st.success("✅ 合併完成！")

                    # 顯示下載按鈕
                    st.download_button(
                        label="📥 下載合併後的 Excel 文件",
                        data=merged_file,
                        file_name="merged_excel_files.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        use_container_width=True,
                    )

                except Exception as e:
                    st.error(f"❌ 合併失敗: {str(e)}")

        # 創建示例文件按鈕
        st.markdown("---")
        if st.button("📝 創建示例文件"):
            create_sample_files()
            st.success("✅ 示例文件已創建完成！")

    else:
        st.info("👆 請選擇要上傳的 Excel 文件")

        # 創建示例文件按鈕
        if st.button("📝 創建示例文件"):
            create_sample_files()
            st.success("✅ 示例文件已創建完成！")


# 移除不再使用的函數，只保留必要的輔助函數


def create_sample_files():
    """創建示例文件"""
    try:
        # 創建示例數據 - 只保留基本的產品和銷售量
        sample_data_a = {
            "產品": ["筆記型電腦", "滑鼠", "鍵盤", "螢幕", "耳機"],
            "銷售量": [15, 45, 32, 18, 28],
        }

        sample_data_b = {
            "產品": ["筆記型電腦", "滑鼠", "鍵盤", "平板電腦", "印表機"],
            "銷售量": [22, 38, 25, 12, 8],
        }

        sample_data_c = {
            "Product": ["Laptop", "Mouse", "Keyboard", "Monitor", "Headphones"],
            "Sales": [18, 42, 29, 15, 35],
        }

        # 保存示例文件
        with pd.ExcelWriter("sample_sales_a.xlsx", engine="openpyxl") as writer:
            pd.DataFrame(sample_data_a).to_excel(
                writer, sheet_name="銷售數據", index=False
            )

        with pd.ExcelWriter("sample_sales_b.xlsx", engine="openpyxl") as writer:
            pd.DataFrame(sample_data_b).to_excel(
                writer, sheet_name="銷售數據", index=False
            )

        with pd.ExcelWriter("sample_sales_c.xlsx", engine="openpyxl") as writer:
            pd.DataFrame(sample_data_c).to_excel(
                writer, sheet_name="Sales_Data", index=False
            )

        st.success("✅ 示例文件創建完成！")

    except Exception as e:
        st.error(f"❌ 創建示例文件時出錯: {str(e)}")


def merge_excel_files(uploaded_files):
    """合併 Excel 文件"""
    output = BytesIO()

    # 存儲所有數據用於創建加總頁面
    all_data_frames = []

    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        for file in uploaded_files:
            try:
                excel_data = pd.read_excel(file, sheet_name=None)

                for sheet_name, df in excel_data.items():
                    # 生成新的工作表名稱
                    base_name = Path(file.name).stem
                    new_sheet_name = f"{base_name}_{sheet_name}"

                    # 限制工作表名稱長度
                    if len(new_sheet_name) > 31:
                        new_sheet_name = new_sheet_name[:31]

                    # 保存到 Excel
                    df.to_excel(writer, sheet_name=new_sheet_name, index=False)

                    # 保存數據用於加總
                    all_data_frames.append(df)

            except Exception as e:
                st.error(f"處理文件 {file.name} 時出錯: {str(e)}")

        # 創建加總頁面
        if all_data_frames:
            try:
                # 從每個數據框提取 [項目, 銷售量] 結構，保留原語言的項目名稱
                summary_frames = []
                for df in all_data_frames:
                    if df is None or df.empty:
                        continue
                    # 找出候選項目列（非數值、非日期）
                    non_numeric_cols = df.select_dtypes(
                        exclude=["number", "datetime", "timedelta", "bool"]
                    ).columns.tolist()
                    item_col = None
                    for col in df.columns:
                        if col in non_numeric_cols:
                            item_col = col
                            break
                    if item_col is None and len(df.columns) > 0:
                        item_col = df.columns[0]
                    # 找出候選銷售量列（數值列，優先匹配關鍵字）
                    numeric_cols = df.select_dtypes(include=["number"]).columns.tolist()
                    if not numeric_cols:
                        continue
                    preferred_keywords = [
                        "銷售",
                        "sales",
                        "quantity",
                        "qty",
                        "數量",
                        "amount",
                        "volume",
                    ]
                    sales_col = None
                    lower_map = {c: str(c).lower() for c in df.columns}
                    for c in numeric_cols:
                        lc = lower_map.get(c, "")
                        if any(k in lc for k in preferred_keywords):
                            sales_col = c
                            break
                    if sales_col is None:
                        sales_col = numeric_cols[0]
                    tmp = df[[item_col, sales_col]].copy()
                    tmp.columns = ["項目", "銷售量"]
                    tmp = tmp[tmp["項目"].notna()]
                    tmp["銷售量"] = pd.to_numeric(
                        tmp["銷售量"], errors="coerce"
                    ).fillna(0)
                    summary_frames.append(tmp)
                if summary_frames:
                    combined = pd.concat(summary_frames, ignore_index=True)
                    grouped = combined.groupby("項目", as_index=False)["銷售量"].sum()
                    grouped.to_excel(writer, sheet_name="數據加總", index=False)
                else:
                    st.warning("⚠️ 無法創建加總頁面：沒有可用的數據列")
            except Exception as e:
                st.error(f"創建加總頁面時出錯: {str(e)}")

    output.seek(0)
    return output.getvalue()


# 直接啟動 Streamlit 應用程式
if __name__ == "__main__":
    # 直接調用 main() 函數啟動 Streamlit 應用程式
    main()
