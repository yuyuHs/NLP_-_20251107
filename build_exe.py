#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
打包腳本：將程式打包成 exe 檔案
"""

import os
import sys
import subprocess


def build_exe():
    """使用 PyInstaller 打包程式"""

    print("=" * 60)
    print("繁體中文詞頻統計工具 - 打包程式")
    print("=" * 60)
    print()

    # 檢查 PyInstaller 是否安裝
    try:
        import PyInstaller
        print("✓ PyInstaller 已安裝")
    except ImportError:
        print("✗ PyInstaller 未安裝")
        print("正在安裝 PyInstaller...")
        subprocess.run([sys.executable, "-m", "pip", "install", "pyinstaller"])

    # PyInstaller 參數
    pyinstaller_args = [
        "pyinstaller",
        "--name=繁體中文詞頻統計工具",  # 執行檔名稱
        "--onefile",  # 打包成單一執行檔
        "--windowed",  # 不顯示命令列視窗（GUI 程式）
        "--clean",  # 清除暫存檔
        "--noconfirm",  # 覆蓋輸出目錄不詢問
        "word_frequency_counter.py"
    ]

    print()
    print("開始打包...")
    print("指令：", " ".join(pyinstaller_args))
    print()

    try:
        # 執行打包
        result = subprocess.run(pyinstaller_args, check=True)

        print()
        print("=" * 60)
        print("✓ 打包完成！")
        print("=" * 60)
        print()
        print("執行檔位置：dist/繁體中文詞頻統計工具.exe")
        print()
        print("您可以將 dist 資料夾中的 exe 檔案複製到任何地方使用")
        print()

    except subprocess.CalledProcessError as e:
        print()
        print("=" * 60)
        print("✗ 打包失敗！")
        print("=" * 60)
        print(f"錯誤：{e}")
        return 1

    return 0


if __name__ == "__main__":
    sys.exit(build_exe())
