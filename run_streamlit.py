#!/usr/bin/env python3
"""
Excel 合併工具啟動器
使用 uv run run_streamlit.py 來啟動 Streamlit 應用程式
"""

import subprocess
import sys
import os


def main():
    print("🚀 正在啟動 Excel 合併工具...")
    print("📱 應用程式將在瀏覽器中打開")
    print("🌐 如果瀏覽器沒有自動打開，請手動訪問: http://localhost:8501")
    print("⏹️  按 Ctrl+C 停止應用程式")
    print("-" * 50)

    try:
        # 獲取當前目錄
        current_dir = os.path.dirname(os.path.abspath(__file__))
        main_file = os.path.join(current_dir, "main.py")

        # 啟動 Streamlit
        result = subprocess.run(
            [
                sys.executable,
                "-m",
                "streamlit",
                "run",
                main_file,
                "--server.port",
                "8501",
                "--server.address",
                "0.0.0.0",
                "--server.runOnSave",
                "false",
                "--logger.level",
                "warning",
            ],
            check=True,
        )

    except KeyboardInterrupt:
        print("\n👋 應用程式已停止")
    except subprocess.CalledProcessError as e:
        print(f"❌ 啟動失敗: {e}")
        print("💡 請確保已安裝依賴項: uv sync")
    except Exception as e:
        print(f"❌ 發生錯誤: {e}")
        print("💡 請確保已安裝依賴項: uv sync")


if __name__ == "__main__":
    main()
