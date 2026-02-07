#!/usr/bin/env python3
"""
stock_chartstart.py の動作確認スクリプト
"""

print("=" * 60)
print("株価分析ツール - 動作確認")
print("=" * 60)

# 1. ライブラリチェック
print("\n[1/4] ライブラリチェック...")
try:
    import pandas as pd
    print("  ✅ pandas")
except ImportError:
    print("  ❌ pandas (自動インストールされます)")

try:
    import yfinance as yf
    print("  ✅ yfinance")
except ImportError:
    print("  ❌ yfinance (自動インストールされます)")

try:
    import xlsxwriter
    print("  ✅ xlsxwriter")
except ImportError:
    print("  ❌ xlsxwriter (自動インストールされます)")

try:
    import openpyxl
    print("  ✅ openpyxl")
except ImportError:
    print("  ❌ openpyxl (自動インストールされます)")

# 2. ファイルチェック
print("\n[2/4] ファイルチェック...")
from pathlib import Path

if Path("stock_chartstart.py").exists():
    print("  ✅ stock_chartstart.py")
else:
    print("  ❌ stock_chartstart.py が見つかりません")

if Path("control.xlsx").exists():
    print("  ✅ control.xlsx")
else:
    print("  ⚠️ control.xlsx (初回実行時に自動生成されます)")

# 3. Pythonバージョンチェック
print("\n[3/4] Pythonバージョン...")
import sys
version = sys.version_info
print(f"  Python {version.major}.{version.minor}.{version.micro}")
if version.major >= 3 and version.minor >= 8:
    print("  ✅ OK")
else:
    print("  ⚠️ Python 3.8以上を推奨")

# 4. 実行コマンド表示
print("\n[4/4] 実行コマンド")
print("=" * 60)
print("\n  python stock_chartstart.py")
print("\n" + "=" * 60)
print("\n✨ 準備完了！上記コマンドで実行してください。")
print("   初回は自動インストールが実行されます（数十秒）。\n")
