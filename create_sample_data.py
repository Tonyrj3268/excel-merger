import pandas as pd
import numpy as np


def create_sample_excel_files():
    """創建示例 Excel 文件用於測試"""

    # 創建第一個示例文件 - 銷售數據 A
    sales_data_a = {
        "產品": ["筆記型電腦", "滑鼠", "鍵盤", "螢幕", "耳機"],
        "銷售量": [15, 45, 32, 18, 28],
        "單價": [25000, 800, 1200, 5000, 1500],
        "日期": ["2024-01-15", "2024-01-16", "2024-01-17", "2024-01-18", "2024-01-19"],
    }

    df_a = pd.DataFrame(sales_data_a)

    with pd.ExcelWriter("sample_sales_a.xlsx", engine="openpyxl") as writer:
        df_a.to_excel(writer, sheet_name="銷售數據", index=False)

        # 添加第二個工作表
        inventory_data = {
            "產品": ["筆記型電腦", "滑鼠", "鍵盤", "螢幕", "耳機"],
            "庫存": [50, 200, 150, 80, 120],
            "供應商": ["A公司", "B公司", "C公司", "D公司", "E公司"],
        }
        pd.DataFrame(inventory_data).to_excel(
            writer, sheet_name="庫存數據", index=False
        )

    print("已創建 sample_sales_a.xlsx")

    # 創建第二個示例文件 - 銷售數據 B
    sales_data_b = {
        "產品": ["筆記型電腦", "滑鼠", "鍵盤", "平板電腦", "印表機"],
        "銷售量": [22, 38, 25, 12, 8],
        "單價": [25000, 800, 1200, 15000, 3000],
        "日期": ["2024-02-15", "2024-02-16", "2024-02-17", "2024-02-18", "2024-02-19"],
    }

    df_b = pd.DataFrame(sales_data_b)

    with pd.ExcelWriter("sample_sales_b.xlsx", engine="openpyxl") as writer:
        df_b.to_excel(writer, sheet_name="銷售數據", index=False)

        # 添加第二個工作表
        customer_data = {
            "客戶": ["客戶A", "客戶B", "客戶C", "客戶D", "客戶E"],
            "購買產品": ["筆記型電腦", "滑鼠", "鍵盤", "平板電腦", "印表機"],
            "購買數量": [2, 5, 3, 1, 1],
        }
        pd.DataFrame(customer_data).to_excel(writer, sheet_name="客戶數據", index=False)

    print("已創建 sample_sales_b.xlsx")

    # 創建第三個示例文件 - 銷售數據 C (英文列名)
    sales_data_c = {
        "Product": ["Laptop", "Mouse", "Keyboard", "Monitor", "Headphones"],
        "Sales": [18, 42, 29, 15, 35],
        "Price": [25000, 800, 1200, 5000, 1500],
        "Date": ["2024-03-15", "2024-03-16", "2024-03-17", "2024-03-18", "2024-03-19"],
    }

    df_c = pd.DataFrame(sales_data_c)

    with pd.ExcelWriter("sample_sales_c.xlsx", engine="openpyxl") as writer:
        df_c.to_excel(writer, sheet_name="Sales_Data", index=False)

        # 添加第二個工作表
        region_data = {
            "Region": ["North", "South", "East", "West", "Central"],
            "Product": ["Laptop", "Mouse", "Keyboard", "Monitor", "Headphones"],
            "Sales": [8, 12, 6, 9, 11],
        }
        pd.DataFrame(region_data).to_excel(
            writer, sheet_name="Region_Data", index=False
        )

    print("已創建 sample_sales_c.xlsx")

    print("\n示例文件創建完成！")
    print("這些文件可以用來測試 Excel 合併工具的功能。")
    print("\n文件說明：")
    print("1. sample_sales_a.xlsx - 包含中文列名的銷售和庫存數據")
    print("2. sample_sales_b.xlsx - 包含中文列名的銷售和客戶數據")
    print("3. sample_sales_c.xlsx - 包含英文列名的銷售和地區數據")


if __name__ == "__main__":
    create_sample_excel_files()
