# 株価チャートExcel生成パイプライン（司令塔 control.xlsx + UX強化 + ログ + NaN/INF対策）
# Python 3.10+
# 依存: pandas, yfinance, xlsxwriter, openpyxl（read_excel用）
#
# 目的:
# - control.xlsx で銘柄を選ぶ（☑/☐）＆プリセット選択
# - 先頭ゼロを保持できるようにTicker列を文字列扱い
# - SUMMARY / TODAYPICKS を「大きく・見やすく・迷わない」UIに（リンク/ゼブラ/色/ズーム）
# - 銘柄名（shortName/longName）を自動表示（取得できない場合はTickerを表示）
#
# 実行:
#   python stock_chart_pipeline.py
#
# 初回:
#   control.xlsx が無ければ作成して終了（編集して再実行）

from __future__ import annotations

import sys
import subprocess
import logging

# ==============================
# 依存ライブラリの自動インストール
# ==============================
def ensure_dependencies():
    """必要なライブラリを自動インストール"""
    required = {
        'pandas': 'pandas',
        'yfinance': 'yfinance',
        'xlsxwriter': 'xlsxwriter',
        'openpyxl': 'openpyxl',
    }
    
    missing = []
    for module, package in required.items():
        try:
            __import__(module)
        except ImportError:
            missing.append(package)
    
    if missing:
        print(f"\n📦 必要なライブラリをインストールします: {', '.join(missing)}")
        print("   (初回のみ。数十秒かかる場合があります)")
        
        for package in missing:
            try:
                subprocess.check_call(
                    [sys.executable, '-m', 'pip', 'install', package, '--break-system-packages'],
                    stdout=subprocess.DEVNULL,
                    stderr=subprocess.DEVNULL
                )
                print(f"   ✅ {package} インストール完了")
            except subprocess.CalledProcessError:
                print(f"   ⚠️ {package} のインストールに失敗しました")
                print(f"      手動でインストールしてください: pip install {package}")

# 依存関係チェック
ensure_dependencies()

import traceback
import math
import re
import os
import json
import time
from urllib.request import urlopen, Request
from urllib.error import URLError, HTTPError
from datetime import datetime
from pathlib import Path
from functools import lru_cache
from typing import Dict, List, Tuple, Any, Optional

import pandas as pd
import yfinance as yf
import warnings
warnings.filterwarnings("ignore", message="Data Validation extension is not supported*")



# ==============================
# パス設定
# ==============================
OUTPUT_DIR = Path("output")


# ==============================
# tickers.txt 取り込み（任意）
# ==============================
SCRIPT_DIR = Path(__file__).resolve().parent
TICKERS_TXT = SCRIPT_DIR / "tickers.txt"
TICKERS_TXT_ALT = SCRIPT_DIR / "Tickers.txt"  # 同じフォルダに置けばOK（改行/カンマ/スペース区切り）


def _parse_ticker_blob(text: str) -> List[str]:
    if not text:
        return []
    parts = re.split(r"[\s,]+", text.strip())
    out: List[str] = []
    seen = set()
    for p in parts:
        t = (p or "").strip()
        if not t:
            continue
        if t not in seen:
            seen.add(t)
            out.append(t)
    return out


def load_tickers_from_txt(path: Path) -> List[str]:
    """tickers.txt を読み込んで銘柄リスト化（安全・分かりやすいログ用の前処理）
    - 探索順: 指定path → SCRIPT_DIR → CWD
    - 文字コード: UTF-8(BOMあり)も許容
    - 区切り: 改行/カンマ/スペース
    - 無視: 空行, #コメント行
    """
    try:
        candidates: List[Path] = []
        if path:
            candidates.append(path)
        # 同フォルダ（スクリプト横）
        candidates.append(SCRIPT_DIR / "tickers.txt")
        candidates.append(SCRIPT_DIR / "Tickers.txt")
        # 実行ディレクトリ
        candidates.append(Path.cwd() / "tickers.txt")
        candidates.append(Path.cwd() / "Tickers.txt")

        found: Optional[Path] = None
        for p in candidates:
            try:
                if p and p.exists() and p.is_file():
                    found = p
                    break
            except Exception:
                continue
        if found is None:
            return []

        raw = found.read_text(encoding="utf-8-sig", errors="ignore")
        # コメント行削除
        cleaned_lines = []
        for ln in raw.splitlines():
            s = (ln or "").strip()
            if not s:
                continue
            if s.startswith("#"):
                continue
            cleaned_lines.append(s)
        cleaned = "\n".join(cleaned_lines)
        return _parse_ticker_blob(cleaned)
    except Exception:
        return []


def _merge_unique(base: List[str], extra: List[str]) -> List[str]:
    seen = set()
    out: List[str] = []
    for t in (base or []) + (extra or []):
        tt = str(t).strip()
        if not tt:
            continue
        if tt not in seen:
            seen.add(tt)
            out.append(tt)
    return out





# ==============================
# ユニバース自動生成（入力ゼロ化）
# ==============================
# 方針:
# - 既存パイプラインを壊さず「銘柄リスト決定の前段」に差し込む
# - MARKET: 市場全体の銘柄リスト（USはNasdaq Trader公式のシンボルディレクトリ）
# - JPは当面 Prime150 を「縮小MARKET」として扱う（本命の全Prime/Std/Grwは後で差し替え）
# - キャッシュ: MARKET=日単位, ACTIVE=時間単位（TTLはcontrol.xlsxのSETTINGで変更可能）
#
# 参考（US公式）:
# - nasdaqlisted.txt / otherlisted.txt (Nasdaq Trader Symbol Directory)
#   https://www.nasdaqtrader.com/dynamic/symdir/nasdaqlisted.txt
#   https://www.nasdaqtrader.com/dynamic/symdir/otherlisted.txt
#
# 参考（JP暫定: Prime150構成銘柄CSV）:
#   https://www.jpx.co.jp/automation/markets/indices/jpx-prime150/files/jpxprime150weight_j.csv


def _now_ts() -> float:
    return time.time()


def _ensure_dir(path: Path) -> None:
    try:
        path.mkdir(parents=True, exist_ok=True)
    except Exception:
        pass


def _read_text_url(url: str, timeout: int = 30) -> str:
    req = Request(url, headers={"User-Agent": "Mozilla/5.0"})
    with urlopen(req, timeout=timeout) as r:
        return r.read().decode("utf-8", errors="replace")


def _cache_path(cache_dir: Path, key: str) -> Path:
    safe = "".join(c if (c.isalnum() or c in "._-") else "_" for c in key)
    return cache_dir / f"{safe}.json"


def _cache_is_fresh(path: Path, ttl_sec: int) -> bool:
    try:
        if not path.exists():
            return False
        age = _now_ts() - path.stat().st_mtime
        return age <= ttl_sec
    except Exception:
        return False


def _cache_load_list(path: Path) -> Optional[List[str]]:
    try:
        if not path.exists():
            return None
        obj = json.loads(path.read_text(encoding="utf-8"))
        if isinstance(obj, list):
            return [str(x).strip() for x in obj if str(x).strip()]
    except Exception:
        return None
    return None


def _cache_save_list(path: Path, items: List[str]) -> None:
    try:
        _ensure_dir(path.parent)
        path.write_text(json.dumps(items, ensure_ascii=False, indent=2), encoding="utf-8")
    except Exception:
        pass


def _to_int_setting(v: Any, default: int) -> int:
    try:
        return int(float(str(v).strip()))
    except Exception:
        return default


def _to_str_setting(v: Any, default: str) -> str:
    s = str(v).strip() if v is not None else ""
    return s if s else default


def _normalize_ticker(t: str) -> str:
    return str(t).strip().upper()


def _dedupe_keep_order(items: List[str]) -> List[str]:
    seen = set()
    out: List[str] = []
    for x in items or []:
        if not x:
            continue
        if x in seen:
            continue
        seen.add(x)
        out.append(x)
    return out


_US_NASDAQLISTED = "https://www.nasdaqtrader.com/dynamic/symdir/nasdaqlisted.txt"
_US_OTHERLISTED = "https://www.nasdaqtrader.com/dynamic/symdir/otherlisted.txt"
_JPX_PRIME150_WEIGHT_CSV_J = "https://www.jpx.co.jp/automation/markets/indices/jpx-prime150/files/jpxprime150weight_j.csv"


def _parse_pipe_table(txt: str) -> List[Dict[str, str]]:
    lines = [ln for ln in (txt or "").splitlines() if ln.strip()]
    if not lines:
        return []
    header = [h.strip() for h in lines[0].split("|")]
    rows: List[Dict[str, str]] = []
    for ln in lines[1:]:
        if ln.startswith("File Creation"):
            continue
        parts = ln.split("|")
        if len(parts) != len(header):
            continue
        rows.append({header[i]: parts[i].strip() for i in range(len(header))})
    return rows


def provider_market_us(exchange: str) -> List[str]:
    """US銘柄ユニバース（MARKET）。
    exchange:
      NASDAQ / NYSE / AMEX / ALL
    """
    ex = (exchange or "ALL").upper()
    out: List[str] = []

    # NASDAQ-listed
    try:
        txt = _read_text_url(_US_NASDAQLISTED)
        rows = _parse_pipe_table(txt)
        for r in rows:
            sym = r.get("Symbol", "").strip()
            test = r.get("Test Issue", "").strip()
            if not sym or test == "Y":
                continue
            if ex in ("NASDAQ", "ALL"):
                out.append(_normalize_ticker(sym))
    except Exception as e:
        logging.warning(f"[UNIVERSE][US] nasdaqlisted fetch failed: {e}")

    # Other listings (NYSE/AMEX etc.)
    try:
        txt = _read_text_url(_US_OTHERLISTED)
        rows = _parse_pipe_table(txt)
        for r in rows:
            sym = r.get("ACT Symbol", "").strip()
            exch = r.get("Exchange", "").strip()  # N=NYSE, A=AMEX, ...
            test = r.get("Test Issue", "").strip()
            if not sym or test == "Y":
                continue
            sym = _normalize_ticker(sym)
            if ex == "ALL":
                out.append(sym)
            elif ex == "NYSE" and exch == "N":
                out.append(sym)
            elif ex == "AMEX" and exch == "A":
                out.append(sym)
    except Exception as e:
        logging.warning(f"[UNIVERSE][US] otherlisted fetch failed: {e}")

    return _dedupe_keep_order([x for x in out if x])


def provider_market_jp(exchange: str) -> List[str]:
    """JP銘柄ユニバース（MARKET）。
    まずはPrime150を『縮小ユニバース』として返す（MVP）。
    本命の Prime/Std/Grw 全銘柄は、後で差し替え実装する。
    """
    ex = (exchange or "PRIME").upper()

    # MVP: PRIME は Prime150 を返す（コード→yfinance用に .T を付与）
    if ex in ("PRIME", "ALL", "TOKYO"):
        try:
            txt = _read_text_url(_JPX_PRIME150_WEIGHT_CSV_J)
            # CSVから4桁コードを抽出
            codes = re.findall(r"(?:^|,)(\d{4})(?:,)", txt, flags=re.MULTILINE)
            tickers = [f"{c}.T" for c in codes]
            tickers = [_normalize_ticker(x) for x in tickers]
            return _dedupe_keep_order(tickers)
        except Exception as e:
            logging.warning(f"[UNIVERSE][JP] prime150 fetch failed: {e}")
            return []

    # TODO: STD / GRW / 全体の実装はここに差し替え
    return []


def build_universe_list(global_cfg: Dict[str, str]) -> Tuple[List[str], Dict[str, Any]]:
    """control.xlsx の SETTING (Key/Value) からユニバースを作る。
    Returns:
      tickers, meta
    """
    mode = _to_str_setting(global_cfg.get("UNIVERSE_MODE"), "MANUAL").upper()
    country = _to_str_setting(global_cfg.get("COUNTRY"), "JP").upper()
    exchange = _to_str_setting(global_cfg.get("EXCHANGE"), "ALL").upper()

    cache_dir = Path(_to_str_setting(global_cfg.get("CACHE_DIR"), "cache"))
    ttl_market_days = _to_int_setting(global_cfg.get("CACHE_TTL_MARKET_DAYS"), 7)
    ttl_market_sec = ttl_market_days * 24 * 3600

    meta: Dict[str, Any] = {
        "universe_mode": mode,
        "country": country,
        "exchange": exchange,
        "cache_hit": False,
        "cache_age_sec": None,
        "universe_size": 0,
    }

    if mode == "MANUAL":
        return [], meta

    _ensure_dir(cache_dir)

    cache_key = f"universe_{mode}_{country}_{exchange}"
    cpath = _cache_path(cache_dir, cache_key)

    if _cache_is_fresh(cpath, ttl_market_sec):
        items = _cache_load_list(cpath) or []
        meta["cache_hit"] = True
        try:
            meta["cache_age_sec"] = _now_ts() - cpath.stat().st_mtime
        except Exception:
            meta["cache_age_sec"] = None
        meta["universe_size"] = len(items)
        return items, meta

    items: List[str] = []
    try:
        if country == "US":
            items = provider_market_us(exchange)
        elif country == "JP":
            items = provider_market_jp(exchange)
        else:
            items = []
    except Exception as e:
        logging.warning(f"[UNIVERSE] provider error: {e}")
        items = []

    items = _dedupe_keep_order([_normalize_ticker(x) for x in items if x])
    meta["universe_size"] = len(items)

    if items:
        _cache_save_list(cpath, items)

    return items, meta



def notify_completion(output_path: Path, success_count: int, fail_count: int) -> None:
    """Console + popup completion notice (non-fatal if UI not available)."""
    try:
        msg = (
            f"Excel出力が完了しました。\n\n"
            f"出力: {output_path}\n"
            f"成功: {success_count}  失敗(スキップ): {fail_count}\n"
        )
        # A) console banner
        print("\n" + "=" * 72)
        print("✅ 完了")
        print(msg)
        print("=" * 72 + "\n")

        # C) popup dialog (best-effort)
        try:
            import tkinter as tk
            from tkinter import messagebox

            root = tk.Tk()
            root.withdraw()
            messagebox.showinfo("株価分析Excelツール", msg)
            root.destroy()
        except Exception:
            # Headless / tkinter unavailable: just ignore
            pass
    except Exception:
        # Never break pipeline by notification
        pass


def open_file_with_default_app(path: Path) -> bool:
    """Open file with the OS default application. Non-fatal and non-blocking."""
    try:
        import os
        import sys
        import subprocess

        p = str(Path(path).resolve())

        if sys.platform.startswith("win"):
            os.startfile(p)  # type: ignore[attr-defined]
        elif sys.platform == "darwin":
            subprocess.Popen(["open", p], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
        else:
            # headless環境でも固まらないように非同期で起動
            subprocess.Popen(["xdg-open", p], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
        return True
    except Exception as e:
        logging.warning(f"[WARN] failed to open output file: {path} ({e})")
        return False



def cleanup_old_outputs(output_dir: Path, pattern: str, keep_latest_n: int) -> int:
    """Delete old output files, keeping only the latest N. Returns deleted count."""
    try:
        keep_latest_n = max(1, int(keep_latest_n))
    except Exception:
        keep_latest_n = 3

    out = Path(output_dir)
    files = [p for p in out.glob(pattern) if p.is_file()]
    files.sort(key=lambda p: p.stat().st_mtime, reverse=True)

    to_delete = files[keep_latest_n:]
    deleted = 0
    for p in to_delete:
        try:
            p.unlink()
            deleted += 1
        except PermissionError:
            logging.warning(f"[WARN] could not delete (locked): {p.name}")
        except Exception as e:
            logging.warning(f"[WARN] could not delete: {p.name} ({e})")

    logging.info(f"[CLEANUP] keep_latest_n={keep_latest_n} found={len(files)} deleted={deleted}")
    return deleted


def append_failures_sheet(xlsx_path: Path, failures: List[Dict[str, str]]) -> None:
    """Append a FAILURES sheet with skipped tickers, if any. Non-fatal."""
    if not failures:
        return
    try:
        from openpyxl import load_workbook
        wb = load_workbook(xlsx_path)
        sheet_name = "FAILURES"
        if sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            # clear existing
            wb.remove(ws)
        ws = wb.create_sheet(sheet_name)
        ws.append(["Ticker", "Stage", "Error"])
        for r in failures:
            ws.append([r.get("ticker", ""), r.get("stage", ""), r.get("error", "")])
        # simple width
        for col, w in zip(["A","B","C"],[16,16,80]):
            ws.column_dimensions[col].width = w
        wb.save(xlsx_path)
    except PermissionError:
        logging.warning("[EXCEL] FAILURES sheet skipped: output xlsx is open/locked.")
    except Exception:
        logging.exception("[EXCEL] FAILURES sheet append failed (non-fatal)")

def safe_auto_append_topn(control_path: Path, summary_df: "pd.DataFrame", scan_cfg: Dict[str, Any]) -> None:
    """Append top N tickers into control.xlsx SETTINGS safely."""
    n = int(scan_cfg.get("AUTO_APPEND_TOPN", 0) or 0)
    if n <= 0:
        return

    try:
        from openpyxl import load_workbook
        wb = load_workbook(control_path)
    except PermissionError:
        logging.warning("[CONTROL] AUTO_APPEND_TOPN skipped: control.xlsx is open/locked.")
        return
    except Exception:
        logging.exception("[CONTROL] AUTO_APPEND_TOPN skipped: failed to open control.xlsx")
        return

    # AUTO_APPEND対象シート（新: TICKER_LIST / 旧: SETTINGS）
    if TICKER_SHEET_PRIMARY in wb.sheetnames:
        target_sheet = TICKER_SHEET_PRIMARY
    elif TICKER_SHEET_LEGACY in wb.sheetnames:
        target_sheet = TICKER_SHEET_LEGACY
    else:
        logging.warning("[CONTROL] AUTO_APPEND_TOPN skipped: TICKER_LIST/SETTINGS sheet not found.")
        return

    ws = wb[target_sheet]

    header_row = None
    for rr in range(1, 30):
        row_vals = []
        for cc in range(1, 30):
            v = ws.cell(rr, cc).value
            row_vals.append(str(v).strip() if v is not None else "")
        if "Ticker" in row_vals and "Enabled" in row_vals:
            header_row = rr
            break
    if header_row is None:
        logging.warning("[CONTROL] AUTO_APPEND_TOPN skipped: header row not found.")
        return

    headers = {(str(ws.cell(header_row, cc).value).strip() if ws.cell(header_row, cc).value else ""): cc for cc in range(1, 80)}
    col_ticker = headers.get("Ticker")
    col_enabled = headers.get("Enabled")
    col_reco = headers.get("Recommend")
    col_name = headers.get("Name")
    col_note = headers.get("Note")
    if not col_ticker or not col_enabled:
        logging.warning("[CONTROL] AUTO_APPEND_TOPN skipped: required columns missing.")
        return

    existing = set()
    for rr in range(header_row + 1, ws.max_row + 1):
        v = ws.cell(rr, col_ticker).value
        if v is None:
            continue
        t = str(v).strip()
        if t:
            existing.add(t)

    if "Ticker" not in summary_df.columns:
        logging.warning("[CONTROL] AUTO_APPEND_TOPN skipped: summary_df has no Ticker column.")
        return

    cand = summary_df["Ticker"].astype(str).tolist()
    if bool(scan_cfg.get("SHOW_ONLY_GREEN", True)) and "Status" in summary_df.columns:
        cand = [t for t, st in zip(summary_df["Ticker"].astype(str).tolist(), summary_df["Status"].astype(str).tolist()) if str(st).startswith("🟢")]
    cand = [t for t in cand if t and t not in existing][:n]
    if not cand:
        logging.info("[CONTROL] AUTO_APPEND_TOPN: nothing to append.")
        return

    start_row = ws.max_row + 1
    for i, t in enumerate(cand):
        rr = start_row + i
        ws.cell(rr, col_ticker).value = t
        ws.cell(rr, col_enabled).value = "☐"
        if col_reco:
            ws.cell(rr, col_reco).value = "🟡"
        if col_name:
            ws.cell(rr, col_name).value = ""
        if col_note:
            ws.cell(rr, col_note).value = "auto-added from scan"

    try:
        wb.save(control_path)
        logging.info(f"[CONTROL] AUTO_APPEND_TOPN={n}: existing={len(existing)} candidates={len(cand)} appended={len(cand)} (save OK)")
    except PermissionError:
        logging.warning("[CONTROL] AUTO_APPEND_TOPN skipped: control.xlsx is open/locked (save failed).")
    except Exception:
        logging.exception("[CONTROL] AUTO_APPEND_TOPN failed on save.")
OUTPUT_DIR.mkdir(exist_ok=True)

LOG_DIR = Path("logs")
LOG_DIR.mkdir(exist_ok=True)

CONTROL_FILE = Path("control.xlsx")          # 司令塔（ユーザーが触る）

# --- Control sheet names (unified) ---
TICKER_SHEET_PRIMARY = "TICKER_LIST"
TICKER_SHEET_LEGACY = "SETTINGS"
SETTING_SHEET_PRIMARY = "SETTING"
SETTING_SHEET_LEGACY = "GLOBAL"

LAST_SUCCESS_FILE = LOG_DIR / "last_success.txt"

CONTROL_BACKUP_DIR = Path("control_backups")
CONTROL_BACKUP_DIR.mkdir(exist_ok=True)


# ==============================
# デフォルト設定
# ==============================
TIMEFRAME = "1y"
INTERVAL = "1d"
MA_WINDOWS = [5, 25, 75]

DEFAULT_PARAMS = {
    "RSI_ENTRY": 40,
    "RSI_EXIT": 65,
    "PF_FILTER": 1.2,
}

CHECK_ON = "☑"
CHECK_OFF = "☐"

DEFAULT_TICKER_LIST = [
    "AAPL", "MSFT", "GOOGL", "AMZN", "NVDA", "TSLA", "META",
    "SPY", "QQQ", "DIA",
    "7203.T", "6758.T", "9984.T", "8306.T", "9432.T", "7974.T",
    # 先頭ゼロ系の例（市場サフィックスは適宜）
    "000660.KS",
]

PRESETS: Dict[str, Dict[str, float]] = {
    "swing": {"RSI_ENTRY": 40, "RSI_EXIT": 65, "PF_FILTER": 1.2},
    "daytrade": {"RSI_ENTRY": 35, "RSI_EXIT": 60, "PF_FILTER": 1.1},
    "conservative": {"RSI_ENTRY": 45, "RSI_EXIT": 70, "PF_FILTER": 1.4},
}


# ==============================
# 日本語UI（列名/説明コメント）
# ==============================
JP_HEADERS = {
    "Ticker": "銘柄コード",
    "Name": "銘柄名",
    "Status": "状態",
    "Reason": "理由",
    "Score": "スコア",
    "Entry": "買いシグナル",
    "Exit": "売りシグナル",
    "PF": "収益性(PF)",
    "WinRate(%)": "勝率(%)",
    "TotalPnL(%)": "合計損益(%)",
    "MaxDD(%)": "最大下落率(%)",
    "Trades": "取引回数",
    "Recommend": "推し",
    "PerfStatus": "検証状況",
}

HEADER_COMMENTS = {
    "Ticker": "銘柄を識別するコードです（例: AAPL / 7203.T）。\n韓国株などは市場サフィックスが必要な場合があります（例: 000660.KS）。",
    "Name": "銘柄名です。control.xlsx の Name を優先し、空なら取得できる範囲で自動取得します。",
    "Status": "今日の状態（見出し用）。\n🟢=買い候補 / 🔴=売り（注意） / ⚪=様子見",
    "Reason": "状態になった主な理由（短文）。\n詳細は銘柄シートのチャートで確認できます。",
    "Score": "0〜100 の参考スコア。\nEntry/ExitやRSI、PFなどを雑に合成した“見やすさ重視”の指標です（推奨ではありません）。",
    "Entry": "買いシグナル。条件が揃ったら True。",
    "Exit": "売り/手仕舞いシグナル。条件が揃ったら True。",
    "PF": "Profit Factor（勝ちの合計 ÷ 負けの合計）。\n1.0未満は不利、1.2以上は良好の目安。負けが無いと∞になります。",
    "WinRate(%)": "勝率（%）。勝った取引の割合です。",
    "TotalPnL(%)": "このルールでの合計損益（%）の目安です。",
    "MaxDD(%)": "最大ドローダウン（最大下落率）。小さいほど安定です。",
    "Trades": "この期間での取引回数。少なすぎると統計的に弱いです。",
    "Recommend": "手動の注目フラグ。\n⭐=殿堂/常設の推し \n🟡=注目/監視",
    "PerfStatus": "この期間の検証の信頼度。取引回数が少ないほど参考度は下がります。",
}



# ==============================
# フォント / カラーテーマ（Excel側で無いフォントは自動で代替されます）
# ==============================
FONT_NAME = "Hiragino Maru Gothic Pro W4"  # macなら入っていることが多い。Windowsだと代替フォントに置換される場合あり。
FONT_SIZE_BASE = 12

THEME = {'text_muted': '#475569', 'header_bg': '#E5E7EB', 'zebra_bg': '#F8FAFC', 'section_bg': '#111827', 'link': '#2563EB', 'entry_bg': '#DCFCE7', 'exit_bg': '#FEE2E2'}

def add_fmt(wb, props: dict) -> object:
    """全フォーマットのフォント統一。"""
    base = {"font_name": FONT_NAME, "font_size": FONT_SIZE_BASE}
    base.update(props)
    return wb.add_format(base)



# ==============================
# ログ設定
# ==============================
def setup_logging() -> Tuple[Path, Path]:
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    run_log = LOG_DIR / f"run_{ts}.log"
    err_log = LOG_DIR / f"error_{ts}.txt"

    logger = logging.getLogger()
    logger.setLevel(logging.INFO)
    logger.handlers.clear()

    fmt = logging.Formatter("%(asctime)s [%(levelname)s] %(message)s")

    fh = logging.FileHandler(run_log, encoding="utf-8")
    fh.setLevel(logging.INFO)
    fh.setFormatter(fmt)

    sh = logging.StreamHandler()
    sh.setLevel(logging.INFO)
    sh.setFormatter(fmt)

    logger.addHandler(fh)
    logger.addHandler(sh)

    logging.info("Logging started.")
    logging.info(f"Run log: {run_log}")
    logging.info(f"Error log (on exception): {err_log}")
    logging.info(f"Working dir: {Path.cwd()}")

    return run_log, err_log


def _backup_control(path: Path) -> None:
    if not path.exists():
        return
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    backup = CONTROL_BACKUP_DIR / f"control_{ts}.xlsx"
    backup.write_bytes(path.read_bytes())
    logging.info(f"[CONTROL] backup -> {backup}")


def _as_enabled(v: Any) -> bool:
    if v is None:
        return False
    if isinstance(v, bool):
        return bool(v)
    if isinstance(v, (int, float)) and not pd.isna(v):
        return bool(int(v))
    s = str(v).strip().upper()
    return s in ("TRUE", "1", "Y", "YES", CHECK_ON)


def _load_existing_control_values(path: Path) -> Dict[str, Any]:
    out: Dict[str, Any] = {}
    try:
        settings = pd.read_excel(path, sheet_name=_get_ticker_sheet_name(CONTROL_FILE), engine="openpyxl", skiprows=2, dtype={"Ticker": str})
        settings = settings.dropna(subset=["Ticker"])
        rows = []
        for _, r in settings.iterrows():
            rows.append({
                "Ticker": str(r.get("Ticker", "")).strip(),
                "Enabled": _as_enabled(r.get("Enabled")),
                "Name": "" if pd.isna(r.get("Name")) else str(r.get("Name")),
                "Recommend": "" if pd.isna(r.get("Recommend")) else str(r.get("Recommend")),
                "Note": "" if pd.isna(r.get("Note")) else str(r.get("Note")),
            })
        out["settings_rows"] = rows
    except Exception:
        pass

    try:
        preset = pd.read_excel(path, sheet_name="PRESET", engine="openpyxl", skiprows=2)
        preset = preset.dropna(subset=["Preset"])
        sel = None
        for _, r in preset.iterrows():
            if _as_enabled(r.get("Selected")):
                sel = str(r.get("Preset")).strip()
                break
        out["preset_selected"] = sel
    except Exception:
        pass

    try:
        gmap = {}
        for sheet in (SETTING_SHEET_PRIMARY, SETTING_SHEET_LEGACY):
            try:
                g = pd.read_excel(path, sheet_name=sheet, engine="openpyxl", skiprows=2)
                g = g.dropna(subset=["Key", "Value"])
                gmap = {str(k).strip(): str(v).strip() for k, v in zip(g["Key"], g["Value"])}
                if gmap:
                    break
            except Exception:
                continue
        if gmap:
            out["global"] = gmap
    except Exception:
        pass

    try:
        tl = pd.read_excel(path, sheet_name="TICKER_LIST", engine="openpyxl", skiprows=1, dtype={"Ticker": str})
        if "Ticker" in tl.columns:
            tickers = [str(x).strip() for x in tl["Ticker"].dropna().tolist() if str(x).strip()]
            if tickers:
                out["ticker_list"] = tickers
    except Exception:
        pass

    return out


def create_control_workbook(path: Path, existing: Optional[Dict[str, Any]] = None) -> None:
    """
    司令塔UI（☑/☐ + ドロップダウン + 文字列列）を生成
    """
    existing = existing or {}
    logging.info(f"[CONTROL] create: {path}")

    settings_rows = existing.get("settings_rows")
    if not settings_rows:
        settings_rows = [
            {"Ticker": "AAPL", "Enabled": True, "Name": "", "Recommend": "", "Note": ""},
            {"Ticker": "MSFT", "Enabled": True, "Name": "", "Recommend": "", "Note": ""},
            {"Ticker": "GOOGL", "Enabled": True, "Name": "", "Recommend": "", "Note": ""},
            {"Ticker": "7203.T", "Enabled": True, "Name": "", "Recommend": "", "Note": ""},
            {"Ticker": "9984.T", "Enabled": False, "Name": "", "Recommend": "", "Note": "例: SoftBank Group"},
            {"Ticker": "000660.KS", "Enabled": False, "Name": "SK hynix（例）", "Note": "先頭ゼロ保持"},
        ]

    preset_selected = existing.get("preset_selected")
    if preset_selected not in PRESETS:
        preset_selected = "swing"

    global_cfg = existing.get("global") or {"TIMEFRAME": TIMEFRAME, "INTERVAL": INTERVAL}
    ticker_list = existing.get("ticker_list") or DEFAULT_TICKER_LIST

    tickers_df = pd.DataFrame({
        "Ticker": [str(r.get("Ticker", "")).strip() for r in settings_rows],
        "Enabled": [CHECK_ON if bool(r.get("Enabled")) else CHECK_OFF for r in settings_rows],
        "Name": [str(r.get("Name", "") or "") for r in settings_rows],
        "Recommend": [str(r.get("Recommend", "") or "") for r in settings_rows],
        "Note": [str(r.get("Note", "") or "") for r in settings_rows],
    })

    preset_df = pd.DataFrame({
        "Preset": list(PRESETS.keys()),
        "Selected": [CHECK_ON if k == preset_selected else CHECK_OFF for k in PRESETS.keys()],
        "RSI_ENTRY": [PRESETS[k]["RSI_ENTRY"] for k in PRESETS],
        "RSI_EXIT": [PRESETS[k]["RSI_EXIT"] for k in PRESETS],
        "PF_FILTER": [PRESETS[k]["PF_FILTER"] for k in PRESETS],
    })

    global_rows = [
        # --- 基本 ---
        dict(Key="TIMEFRAME", Value=global_cfg.get("TIMEFRAME", TIMEFRAME),
             説明="株価データを取得する期間。例: 1y / 6mo / 2y。長いほど統計が安定（重くなる場合あり）。",
             おすすめ="基本: 2y（迷ったら）", 変更頻度="★☆☆"),
        dict(Key="INTERVAL", Value=global_cfg.get("INTERVAL", INTERVAL),
             説明="ローソク足の種類。例: 1d=日足 / 1wk=週足。通常は1dでOK。",
             おすすめ="基本: 1d", 変更頻度="★☆☆"),
        dict(Key="PROFILE", Value=str(global_cfg.get("PROFILE", "CUSTOM")),
             説明="おすすめ設定をワンクリックで適用（迷ったらここ）。CUSTOMは自由設定。",
             おすすめ="US｜全体スキャン（軽量）", 変更頻度="★★★"),

        # --- 便利機能 ---
        dict(Key="AUTO_IMPORT_TICKERS_TXT", Value=str(global_cfg.get("AUTO_IMPORT_TICKERS_TXT", "ON")),
             説明="ONなら tickers.txt / Tickers.txt を自動読み込みして銘柄候補に追加。",
             おすすめ="ON推奨", 変更頻度="★☆☆"),
        dict(Key="AUTO_APPEND_TOPN", Value=str(global_cfg.get("AUTO_APPEND_TOPN", 0)),
             説明="スキャン結果の上位N銘柄を control.xlsx の SETTINGS に自動追記（候補→☐で追加）。0で無効。",
             おすすめ="20（迷ったら）", 変更頻度="★★☆"),

        # --- SCAN（母集団から自動スクリーニング） ---
        dict(Key="SCAN_MODE", Value=str(global_cfg.get("SCAN_MODE", "OFF")),
             説明="ONでユニバース（TICKER_LIST/自動生成）から一括スキャン。OFFなら SETTINGS(☑) のみ。",
             おすすめ="入力ゼロ化ならON", 変更頻度="★★★"),
        dict(Key="SCAN_MAX_TICKERS", Value=str(global_cfg.get("SCAN_MAX_TICKERS", 300)),
             説明="スキャン対象の最大銘柄数。多いほど網羅的だが重くなる。",
             おすすめ="まず1000〜2000", 変更頻度="★★☆"),
        dict(Key="SCAN_TOPK_SHEETS", Value=str(global_cfg.get("SCAN_TOPK_SHEETS", 30)),
             説明="個別チャートシートを作る上位件数。全部作ると重いので制限。",
             おすすめ="100（迷ったら）", 変更頻度="★☆☆"),
        dict(Key="SCAN_SHOW_TOPN", Value=str(global_cfg.get("SCAN_SHOW_TOPN", 200)),
             説明="SUMMARYに表示する上位件数。見やすさ重視の表示制限。",
             おすすめ="200（迷ったら）", 変更頻度="★☆☆"),
        dict(Key="SHOW_ONLY_GREEN", Value=str(global_cfg.get("SHOW_ONLY_GREEN", "OFF")),
             説明="ONなら🟢（参考OKなど良い状態）だけに絞って表示。迷いが減る。",
             おすすめ="まずOFF", 変更頻度="★☆☆"),

        # --- 出力UX ---
        dict(Key="AUTO_OPEN_OUTPUT", Value=str(global_cfg.get("AUTO_OPEN_OUTPUT", "ON")),
             説明="ONならExcel出力後に自動で開く。",
             おすすめ="ON推奨", 変更頻度="★☆☆"),
        dict(Key="OUTPUT_KEEP_LATEST_N", Value=str(global_cfg.get("OUTPUT_KEEP_LATEST_N", 3)),
             説明="output/ の stock_charts_*.xlsx を最新N件だけ残して自動整理。",
             おすすめ="3（迷ったら）", 変更頻度="★☆☆"),

        # --- ユニバース（入力ゼロの核心） ---
        dict(Key="UNIVERSE_MODE", Value=str(global_cfg.get("UNIVERSE_MODE", "MANUAL")),
             説明="銘柄の集め方。MANUAL=手入力 / MARKET=市場全体 / ACTIVE=今日動いている銘柄。",
             おすすめ="MARKET（まずこれ）", 変更頻度="★★★"),
        dict(Key="COUNTRY", Value=str(global_cfg.get("COUNTRY", "US")),
             説明="国・市場。JP=日本株 / US=米国株。（KRは将来）",
             おすすめ="US or JP", 変更頻度="★★☆"),
        dict(Key="EXCHANGE", Value=str(global_cfg.get("EXCHANGE", "ALL")),
             説明="取引所/市場。US: NASDAQ/NYSE/AMEX/ALL。JP: PRIME（将来STD/GRW）。",
             おすすめ="USはALL", 変更頻度="★★☆"),

        # --- キャッシュ（毎回ネット取得しない） ---
        dict(Key="CACHE_DIR", Value=str(global_cfg.get("CACHE_DIR", "cache")),
             説明="銘柄ユニバースのキャッシュ保存先フォルダ（相対パス可）。",
             おすすめ="cache", 変更頻度="★☆☆"),
        dict(Key="CACHE_TTL_MARKET_DAYS", Value=str(global_cfg.get("CACHE_TTL_MARKET_DAYS", 7)),
             説明="MARKETのキャッシュ保持日数。大きいほどネットアクセスが減る。",
             おすすめ="7", 変更頻度="★☆☆"),
        dict(Key="CACHE_TTL_ACTIVE_HOURS", Value=str(global_cfg.get("CACHE_TTL_ACTIVE_HOURS", 3)),
             説明="ACTIVEのキャッシュ保持時間。短いほど最新に近いがネットアクセスが増える。",
             おすすめ="3", 変更頻度="★☆☆"),

        # --- ACTIVE（今日動いてる銘柄だけ） ---
        dict(Key="ACTIVE_TOPN", Value=str(global_cfg.get("ACTIVE_TOPN", 2000)),
             説明="ACTIVEで抽出する上位N件（出来高など）。多いほど網羅的だが重い。",
             おすすめ="2000（迷ったら）", 変更頻度="★★☆"),
        dict(Key="ACTIVE_METRIC", Value=str(global_cfg.get("ACTIVE_METRIC", "volume")),
             説明="ACTIVEの抽出基準。volume=出来高（基本これ）。",
             おすすめ="volume", 変更頻度="★☆☆"),
    ]

    global_df = pd.DataFrame(global_rows)

    ticker_list_df = pd.DataFrame({"Ticker": [str(t).strip() for t in ticker_list if str(t).strip()]})

    with pd.ExcelWriter(path, engine="xlsxwriter") as writer:
        wb = writer.book

        # フォーマット（controlは操作性優先）
        fmt_title = add_fmt(wb, {"bold": True, "font_size": 13})
        fmt_header = add_fmt(wb, {"bold": True, "bg_color": "#E5E7EB", "bottom": 1})
        fmt_hint = add_fmt(wb, {"font_color": "#475569"})
        fmt_check = add_fmt(wb, {"align": "center", "bottom": 1, "font_size": 14})
        fmt_text = add_fmt(wb, {"num_format": "@", "bottom": 1})  # 文字列列（先頭ゼロ保持）

        # TICKER_LIST
        ticker_list_df.to_excel(writer, sheet_name="TICKER_LIST", index=False, startrow=1)
        ws_list = writer.sheets["TICKER_LIST"]
        ws_list.hide_gridlines(2)
        ws_list.set_zoom(130)
        ws_list.write(0, 0, "銘柄リスト（自由に追記OK）", fmt_title)
        ws_list.write(1, 0, "Ticker", fmt_header)
        ws_list.set_column(0, 0, 22, fmt_text)
        ws_list.freeze_panes(2, 0)

        # SETTINGS
        tickers_df.to_excel(writer, sheet_name=TICKER_SHEET_PRIMARY, index=False, startrow=2)
        ws = writer.sheets[TICKER_SHEET_PRIMARY]
        ws.hide_gridlines(2)
        ws.set_zoom(130)
        ws.write(0, 0, "銘柄設定（Enabled が ☑ の銘柄だけ分析）", fmt_title)
        ws.write(1, 0, "Tickerは文字列扱い（先頭ゼロOK）。入力はドロップダウン推奨。", fmt_hint)

        for j, c in enumerate(tickers_df.columns):
            ws.write(2, j, c, fmt_header)

        ws.set_column(0, 0, 22, fmt_text)     # Ticker（文字列）
        ws.set_column(1, 1, 10, fmt_check)    # Enabled（擬似チェック）
        ws.set_column(2, 2, 24)               # Name（任意）
        ws.set_column(3, 3, 10, fmt_check)    # Recommend（⭐/🟡）
        ws.set_column(4, 4, 28)               # Note
        ws.autofilter(2, 0, 2 + len(tickers_df), len(tickers_df.columns) - 1)
        ws.freeze_panes(3, 0)

        # Enabled: ☑/☐ のデータ検証
        ws.data_validation(3, 1, 3 + max(len(tickers_df), 200), 1, {
            "validate": "list",
            "source": [CHECK_ON, CHECK_OFF],
        })
        ws.conditional_format(3, 1, 3 + max(len(tickers_df), 200), 1, {
            "type": "cell", "criteria": "==", "value": f'"{CHECK_ON}"',
            "format": add_fmt(wb, {"bg_color": "#DCFCE7", "align": "center", "font_size": 14})
        })
        ws.conditional_format(3, 1, 3 + max(len(tickers_df), 200), 1, {
            "type": "cell", "criteria": "==", "value": f'"{CHECK_OFF}"',
            "format": add_fmt(wb, {"bg_color": "#F8FAFC", "align": "center", "font_size": 14})
        })

        # Recommend: ⭐/🟡 のデータ検証
        ws.data_validation(3, 3, 3 + max(len(tickers_df), 200), 3, {
            "validate": "list",
            "source": ["⭐", "🟡", ""],
        })
        ws.conditional_format(3, 3, 3 + max(len(tickers_df), 200), 3, {
            "type": "cell", "criteria": "==", "value": '"⭐"',
            "format": add_fmt(wb, {"bg_color": "#FEF9C3", "align": "center", "font_size": 14})
        })
        ws.conditional_format(3, 3, 3 + max(len(tickers_df), 200), 3, {
            "type": "cell", "criteria": "==", "value": '"🟡"',
            "format": add_fmt(wb, {"bg_color": "#DBEAFE", "align": "center", "font_size": 14})
        })


        # Ticker列：ドロップダウン（TICKER_LIST参照）
        ws.data_validation(3, 0, 3 + max(len(tickers_df), 200), 0, {
            "validate": "list",
            "source": "=TICKER_LIST!$A$2:$A$500",
        })

        # PRESET
        preset_df.to_excel(writer, sheet_name="PRESET", index=False, startrow=2)
        ws = writer.sheets["PRESET"]
        ws.hide_gridlines(2)
        ws.set_zoom(130)
        ws.write(0, 0, "プリセット（Selected を ☑ にすると採用。複数なら先頭を採用）", fmt_title)
        ws.write(1, 0, "おすすめ：Selected は1つだけ ☑", fmt_hint)
        for j, c in enumerate(preset_df.columns):
            ws.write(2, j, c, fmt_header)

        ws.set_column(0, 0, 16)
        ws.set_column(1, 1, 12, fmt_check)
        ws.set_column(2, 4, 12)
        ws.autofilter(2, 0, 2 + len(preset_df), len(preset_df.columns) - 1)
        ws.freeze_panes(3, 0)

        ws.data_validation(3, 1, 3 + max(len(preset_df), 50), 1, {
            "validate": "list",
            "source": [CHECK_ON, CHECK_OFF],
        })

        # SETTING（グローバル設定 + 出力設定）
        global_df.to_excel(writer, sheet_name="SETTING", index=False, startrow=2)
        ws = writer.sheets["SETTING"]
        ws.hide_gridlines(2)
        ws.set_zoom(140)

        # タイトル/ヒント
        ws.set_row(0, 28)
        ws.set_row(1, 22)
        ws.write(0, 0, "設定（Valueだけ変更OK）", fmt_title)
        ws.write(1, 0, "迷ったらおすすめを使ってOK。Value列が編集対象です。", fmt_hint)

        # ヘッダ
        ws.set_row(2, 20)
        for j, c in enumerate(global_df.columns):
            ws.write(2, j, c, fmt_header)

        # 見た目（文字切れ防止）
        fmt_key = add_fmt(wb, {"bottom": 1})
        fmt_value = add_fmt(wb, {"num_format": "@", "bg_color": "#DCFCE7", "bottom": 1})  # 編集対象を強調
        fmt_help = add_fmt(wb, {"text_wrap": True, "valign": "top", "bg_color": "#F8FAFC", "bottom": 1})

        # 列幅：Key/Valueは固定、説明は広く
        ws.set_column(0, 0, 22, fmt_key)      # Key
        ws.set_column(1, 1, 16, fmt_value)    # Value（編集）
        ws.set_column(2, 2, 70, fmt_help)     # 説明
        ws.set_column(3, 3, 22, fmt_help)     # おすすめ
        ws.set_column(4, 4, 12, fmt_help)     # 変更頻度

        # 行高：説明が長くても読めるように少し広め（データ行）
        data_rows = max(len(global_df), 40)
        for rr in range(3, 3 + data_rows):
            ws.set_row(rr, 36)

        # Value列：迷わないためのドロップダウン（データ検証）
        # ※国や市場により選択肢が変わる項目は、まずは「全部入り」を提示して迷子を防ぐ。
        dv_on_off = ["ON", "OFF"]
        dv_universe = ["MANUAL", "MARKET", "ACTIVE"]
        dv_country = ["JP", "US", "KR"]
        dv_exchange = ["ALL", "NASDAQ", "NYSE", "AMEX", "PRIME", "STD", "GRW"]
        dv_interval = ["1d", "1wk"]
        dv_timeframe = ["6mo", "1y", "2y", "5y"]
        dv_metric = ["volume", "value"]

        dv_map = {
            "AUTO_IMPORT_TICKERS_TXT": (dv_on_off, "tickers.txt を自動で取り込むか（通常ON）"),
            "SCAN_MODE": (dv_on_off, "ON=母集団を自動スキャン / OFF=☑だけ分析"),
            "SHOW_ONLY_GREEN": (dv_on_off, "ON=🟢だけ表示（迷いが減る）"),
            "AUTO_OPEN_OUTPUT": (dv_on_off, "出力Excelを自動で開くか"),
            "UNIVERSE_MODE": (dv_universe, "銘柄の集め方（MARKET推奨）"),
            "COUNTRY": (dv_country, "市場の国（JP/US）"),
            "EXCHANGE": (dv_exchange, "市場（US: NASDAQ/NYSE/AMEX/ALL, JP: PRIME/STD/GRW）"),
            "INTERVAL": (dv_interval, "足の種類（通常1d）"),
            "TIMEFRAME": (dv_timeframe, "取得期間（通常1y〜2y）"),
            "ACTIVE_METRIC": (dv_metric, "ACTIVE抽出の基準（volume推奨）"),
        }

        # startrow=2 (0-index)なので、データはrow=3から始まる
        for i, k in enumerate(global_df["Key"].astype(str).tolist()):
            kk = (k or "").strip()
            if kk in dv_map:
                choices, msg = dv_map[kk]
                ws.data_validation(3 + i, 1, 3 + i, 1, {
                    "validate": "list",
                    "source": choices,
                    "input_title": kk,
                    "input_message": msg,
                })

        ws.freeze_panes(3, 0)

    _apply_setting_dependent_dropdowns(path)

    logging.info("[CONTROL] created OK")


# ==============================
# SETTING: 連動ドロップダウン（COUNTRY → EXCHANGE）
#  - xlsxwriterは依存リストを作りにくいので、生成後にopenpyxlで追記する（堅牢）
# ==============================
def _apply_setting_dependent_dropdowns(control_xlsx_path: Path) -> None:
    """
    SETTINGシートのValue列にデータ検証（ドロップダウン）を追加。
    - EXCHANGE は COUNTRY に連動（INDIRECT）
    - 他は固定リスト
    失敗してもツール全体は落とさない（non-fatal）。
    """
    try:
        from openpyxl import load_workbook
        from openpyxl.worksheet.datavalidation import DataValidation
        from openpyxl.workbook.defined_name import DefinedName

        wb = load_workbook(control_xlsx_path)

        sheet_name = SETTING_SHEET_PRIMARY if SETTING_SHEET_PRIMARY in wb.sheetnames else (SETTING_SHEET_LEGACY if SETTING_SHEET_LEGACY in wb.sheetnames else None)
        if sheet_name is None:
            return
        ws = wb[sheet_name]

        # 既存DVをクリア（行挿入などでセル参照がズレるため）
        ws.data_validations.dataValidation = []

        # header detection
        header_row = None
        col_key = None
        col_val = None
        for r in range(1, 40):
            row = [ws.cell(r, c).value for c in range(1, 12)]
            if "Key" in row and "Value" in row:
                header_row = r
                col_key = row.index("Key") + 1
                col_val = row.index("Value") + 1
                break
        if header_row is None:
            header_row, col_key, col_val = 3, 1, 2

        def find_key_row(key: str):
            for rr in range(header_row + 1, ws.max_row + 1):
                v = ws.cell(rr, col_key).value
                if v is None:
                    continue
                if str(v).strip() == key:
                    return rr
            return None

        row_country = find_key_row("COUNTRY")
        row_exchange = find_key_row("EXCHANGE")
        if row_country is None or row_exchange is None:
            return

        dv_name = "DV"
        if dv_name in wb.sheetnames:
            wb.remove(wb[dv_name])
        dv = wb.create_sheet(dv_name)
        dv.sheet_state = "hidden"

        lists = {
            "PROFILE": ["CUSTOM", "US｜全体スキャン（軽量）", "US｜全体スキャン（強め）", "US｜今日動いてる（ACTIVE）", "JP｜Prime150（軽量）", "🧪 超軽量（動作確認）"],
                        "UNIVERSE_MODE": ["MANUAL", "MARKET", "ACTIVE"],
            "COUNTRY": ["JP", "US", "KR"],
            "EX_US": ["ALL", "NASDAQ", "NYSE", "AMEX"],
            "EX_JP": ["PRIME", "STD", "GRW"],
            "EX_KR": ["KRX", "KOSPI", "KOSDAQ"],
            "ONOFF": ["ON", "OFF"],
            "TIMEFRAME": ["6mo", "1y", "2y", "5y"],
            "INTERVAL": ["1d", "1wk"],
            "ACTIVE_METRIC": ["volume", "value"],
        }

        # remove existing defined name if present
        def remove_defined_name(name: str):
            try:
                if name in wb.defined_names:
                    del wb.defined_names[name]
            except Exception:
                pass

        col = 1
        for name, vals in lists.items():
            dv.cell(1, col).value = name
            for i, v in enumerate(vals, start=2):
                dv.cell(i, col).value = v
            end_row = 1 + len(vals)
            ref = f"'{dv_name}'!${dv.cell(2, col).column_letter}$2:${dv.cell(end_row, col).column_letter}${end_row}"
            remove_defined_name(name)
            wb.defined_names.add(DefinedName(name=name, attr_text=ref))
            col += 1

        def add_list_validation(cell_addr: str, formula: str):
            # 入力メッセージ（黄色い吹き出し）は表示位置がズレやすいので無効化
            obj = DataValidation(type="list", formula1=formula, allow_blank=True, showDropDown=True)
            obj.showInputMessage = False
            obj.showErrorMessage = True
            obj.showInputMessage = False
            obj.showErrorMessage = True
            ws.add_data_validation(obj)
            obj.add(cell_addr)

        keys_to_named = {
            "PROFILE": "PROFILE",
            "PROFILE": "PROFILE",
            "UNIVERSE_MODE": "UNIVERSE_MODE",
            "COUNTRY": "COUNTRY",
            "SCAN_MODE": "ONOFF",
            "AUTO_IMPORT_TICKERS_TXT": "ONOFF",
            "SHOW_ONLY_GREEN": "ONOFF",
            "AUTO_OPEN_OUTPUT": "ONOFF",
            "TIMEFRAME": "TIMEFRAME",
            "INTERVAL": "INTERVAL",
            "ACTIVE_METRIC": "ACTIVE_METRIC",
        }
        for key, nm in keys_to_named.items():
            rr = find_key_row(key)
            if rr:
                add_list_validation(ws.cell(rr, col_val).coordinate, f"={nm}")

        # dependent exchange: =INDIRECT("EX_"&$B$<country_row>)
        country_abs = f"${ws.cell(row_country, col_val).column_letter}${row_country}"
        add_list_validation(ws.cell(row_exchange, col_val).coordinate, f'=INDIRECT("EX_"&{country_abs})')

        # invalid EXCHANGE を赤くして「気づける」ようにする
        try:
            from openpyxl.styles import PatternFill
            from openpyxl.formatting.rule import FormulaRule

            ex_cell = ws.cell(row_exchange, col_val).coordinate
            # COUNTIF(INDIRECT("EX_"&$B$<country_row>), <exchange_cell>)=0
            ex_abs = f"${ws.cell(row_exchange, col_val).column_letter}${row_exchange}"
            formula = f'COUNTIF(INDIRECT("EX_"&{country_abs}),{ex_abs})=0'
            fill = PatternFill(start_color="FEE2E2", end_color="FEE2E2", fill_type="solid")
            rule = FormulaRule(formula=[formula], fill=fill)
            ws.conditional_formatting.add(ex_cell, rule)
        except Exception:
            pass

        # readability tweaks (best effort)
        for c, w in zip(["A", "B", "C", "D", "E"], [22, 16, 65, 18, 10]):
            ws.column_dimensions[c].width = w
        ws.sheet_view.zoomScale = 140

        
        # UI normalize: row heights / wrap / widths（文字切れを根絶）
        try:
            # columns
            headers = {ws.cell(header_row, c).value: c for c in range(1, 30)}
            col_desc = headers.get("説明", None)

            # widths（A-E想定）
            for c, w in zip(["A", "B", "C", "D", "E"], [18, 16, 72, 18, 10]):
                ws.column_dimensions[c].width = w

            # row heights（設定行は統一。PROFILEだけ少し高く）
            row_profile = find_key_row("PROFILE")
            for rr in range(header_row + 1, ws.max_row + 1):
                # 罫線だけの空行などを除外
                if ws.cell(rr, col_key).value is None:
                    continue
                ws.row_dimensions[rr].height = 46
            if row_profile:
                ws.row_dimensions[row_profile].height = 56

            # wrap for 説明列（あれば）
            if col_desc:
                for rr in range(header_row + 1, ws.max_row + 1):
                    cell = ws.cell(rr, col_desc)
                    if cell.value is None:
                        continue
                    cell.alignment = cell.alignment.copy(wrap_text=True, vertical="center")

            # Value列も縦中央寄せ（視認性）
            for rr in range(header_row + 1, ws.max_row + 1):
                vcell = ws.cell(rr, col_val)
                vcell.alignment = vcell.alignment.copy(vertical="center")

            ws.sheet_view.zoomScale = 140
        except Exception:
            pass

        wb.save(control_xlsx_path)
    except Exception:
        # non-fatal
        logging.exception("[CONTROL] dependent dropdown apply failed (non-fatal)")


# ==============================
# SETTING: プロフィール（ワンクリック設定）
#  - PROFILE を選ぶだけで「おすすめ値」を一括適用（Value入力を減らす）
# ==============================
PROFILE_DEFAULT = "CUSTOM"

PROFILE_PRESETS: Dict[str, Dict[str, str]] = {
    # US
    "US｜全体スキャン（軽量）": {
        "UNIVERSE_MODE": "MARKET", "COUNTRY": "US", "EXCHANGE": "ALL",
        "SCAN_MODE": "ON", "SCAN_MAX_TICKERS": "500", "SCAN_TOPK_SHEETS": "30", "SCAN_SHOW_TOPN": "200",
        "TIMEFRAME": "2y", "INTERVAL": "1d", "SHOW_ONLY_GREEN": "OFF",
    },
    "US｜全体スキャン（強め）": {
        "UNIVERSE_MODE": "MARKET", "COUNTRY": "US", "EXCHANGE": "ALL",
        "SCAN_MODE": "ON", "SCAN_MAX_TICKERS": "2000", "SCAN_TOPK_SHEETS": "60", "SCAN_SHOW_TOPN": "300",
        "TIMEFRAME": "2y", "INTERVAL": "1d", "SHOW_ONLY_GREEN": "OFF",
    },
    "US｜今日動いてる（ACTIVE）": {
        "UNIVERSE_MODE": "ACTIVE", "COUNTRY": "US", "EXCHANGE": "ALL",
        "ACTIVE_TOPN": "1500", "ACTIVE_METRIC": "volume",
        "SCAN_MODE": "ON", "SCAN_MAX_TICKERS": "1500", "SCAN_TOPK_SHEETS": "50", "SCAN_SHOW_TOPN": "250",
        "TIMEFRAME": "1y", "INTERVAL": "1d", "SHOW_ONLY_GREEN": "OFF",
    },

    # JP (MVP: Prime150)
    "JP｜Prime150（軽量）": {
        "UNIVERSE_MODE": "MARKET", "COUNTRY": "JP", "EXCHANGE": "PRIME",
        "SCAN_MODE": "ON", "SCAN_MAX_TICKERS": "150", "SCAN_TOPK_SHEETS": "50", "SCAN_SHOW_TOPN": "150",
        "TIMEFRAME": "2y", "INTERVAL": "1d", "SHOW_ONLY_GREEN": "OFF",
    },

    # Debug
    "🧪 超軽量（動作確認）": {
        "UNIVERSE_MODE": "MANUAL",
        "SCAN_MODE": "OFF",
        "TIMEFRAME": "6mo", "INTERVAL": "1d",
        "SHOW_ONLY_GREEN": "OFF",
    },
}

def _apply_profile_presets(g: Dict[str, str]) -> Tuple[str, bool]:
    """
    PROFILE が CUSTOM 以外なら、プリセット値を g に上書き適用する。
    Returns (profile, changed)
    """
    profile = str(g.get("PROFILE", PROFILE_DEFAULT)).strip()
    if not profile:
        profile = PROFILE_DEFAULT

    if profile == PROFILE_DEFAULT:
        return profile, False

    preset = PROFILE_PRESETS.get(profile)
    if not preset:
        # unknown profile -> treat as custom
        g["PROFILE"] = PROFILE_DEFAULT
        return PROFILE_DEFAULT, False

    changed = False
    for k, v in preset.items():
        if str(g.get(k, "")).strip() != str(v).strip():
            g[k] = str(v)
            changed = True
    return profile, changed


# ==============================
# UNIVERSE: 設定の安全装置（COUNTRY/EXCHANGE 整合）
# ==============================
def _validate_universe_settings(g: Dict[str, str]) -> Tuple[str, str, bool]:
    """
    Returns (country, exchange, changed)
    - COUNTRY に対して EXCHANGE が不正なとき、デフォルトに自動補正する（コード側）
    """
    country = str(g.get("COUNTRY", "US")).strip().upper() or "US"
    exchange = str(g.get("EXCHANGE", "ALL")).strip().upper() or "ALL"

    valid_map = {
        "US": {"ALL", "NASDAQ", "NYSE", "AMEX"},
        "JP": {"PRIME", "STD", "GRW"},
        "KR": {"KRX", "KOSPI", "KOSDAQ"},
    }
    default_map = {"US": "ALL", "JP": "PRIME", "KR": "KRX"}

    if country not in valid_map:
        country = "US"

    changed = False
    if exchange not in valid_map[country]:
        exchange = default_map[country]
        changed = True

    # normalize back
    g["COUNTRY"] = country
    g["EXCHANGE"] = exchange
    return country, exchange, changed


def _try_write_setting_value(control_xlsx_path: Path, key: str, value: str) -> bool:
    """
    control.xlsx の SETTING/Value を best-effort で書き戻す。
    開いてロックされていたら諦める（non-fatal）。
    """
    try:
        from openpyxl import load_workbook
        wb = load_workbook(control_xlsx_path)
        sheet_name = SETTING_SHEET_PRIMARY if SETTING_SHEET_PRIMARY in wb.sheetnames else (SETTING_SHEET_LEGACY if SETTING_SHEET_LEGACY in wb.sheetnames else None)
        if sheet_name is None:
            return False
        ws = wb[sheet_name]

        # header detection
        header_row = None
        col_key = None
        col_val = None
        for r in range(1, 40):
            row = [ws.cell(r, c).value for c in range(1, 12)]
            if "Key" in row and "Value" in row:
                header_row = r
                col_key = row.index("Key") + 1
                col_val = row.index("Value") + 1
                break
        if header_row is None:
            header_row, col_key, col_val = 3, 1, 2

        for rr in range(header_row + 1, ws.max_row + 1):
            v = ws.cell(rr, col_key).value
            if v is None:
                continue
            if str(v).strip() == key:
                ws.cell(rr, col_val).value = value
                wb.save(control_xlsx_path)
                return True
        return False
    except PermissionError:
        logging.warning(f"[CONTROL] writeback skipped (locked): {control_xlsx_path}")
        return False
    except Exception:
        logging.exception("[CONTROL] writeback failed (non-fatal)")
        return False


def _get_ticker_sheet_name(path: Path) -> str:
    """Prefer TICKER_LIST, fallback to legacy SETTINGS."""
    try:
        from openpyxl import load_workbook
        wb = load_workbook(path, read_only=True, data_only=True)
        if TICKER_SHEET_PRIMARY in wb.sheetnames:
            return TICKER_SHEET_PRIMARY
        if TICKER_SHEET_LEGACY in wb.sheetnames:
            return TICKER_SHEET_LEGACY
    except Exception:
        pass
    return TICKER_SHEET_LEGACY


def _get_setting_sheet_name(path: Path) -> str:
    """Prefer SETTING, fallback to legacy GLOBAL."""
    try:
        from openpyxl import load_workbook
        wb = load_workbook(path, read_only=True, data_only=True)
        if SETTING_SHEET_PRIMARY in wb.sheetnames:
            return SETTING_SHEET_PRIMARY
        if SETTING_SHEET_LEGACY in wb.sheetnames:
            return SETTING_SHEET_LEGACY
    except Exception:
        pass
    return SETTING_SHEET_PRIMARY



def load_control(path: Path) -> Tuple[List[str], Dict[str, float], str, str, Dict[str, str], Dict[str, str], Dict[str, Any], List[str]]:
    """
    Returns:
      tickers: analysis tickers（SCAN_MODE=ON のときは TICKER_LIST を優先）
      params: RSI/PF params
      timeframe/interval
      name_map: ticker -> name（control.xlsx の Name 列が入っていたら採用）
      recommend_map: ticker -> Recommend（⭐/🟡）
      scan_cfg: SCAN_MODE / SCAN_MAX_TICKERS / SCAN_TOPK_SHEETS / SCAN_SHOW_TOPN
      ticker_list: TICKER_LIST の全行（文字列）
    """
    if not path.exists():
        raise FileNotFoundError(str(path))

    # SETTINGS（通常モードの対象）
    settings = pd.read_excel(path, sheet_name=_get_ticker_sheet_name(CONTROL_FILE), engine="openpyxl", skiprows=2,
                             dtype={"Ticker": str, "Name": str, "Recommend": str})
    settings = settings.dropna(subset=["Ticker"])
    settings["EnabledBool"] = settings["Enabled"].apply(_as_enabled)

    # 先頭ゼロ保持のため、stripだけ（数値変換しない）
    settings["Ticker"] = settings["Ticker"].astype(str).str.strip()
    enabled_tickers = settings.loc[settings["EnabledBool"], "Ticker"].tolist()
    enabled_tickers = [t for t in enabled_tickers if t]

    name_map: Dict[str, str] = {}
    recommend_map: Dict[str, str] = {}

    # Name
    if "Name" in settings.columns:
        for _, r in settings.iterrows():
            t = str(r.get("Ticker", "")).strip()
            n = "" if pd.isna(r.get("Name")) else str(r.get("Name")).strip()
            if t and n:
                name_map[t] = n

    # Recommend
    if "Recommend" in settings.columns:
        for _, r in settings.iterrows():
            t = str(r.get("Ticker", "")).strip()
            rec = "" if pd.isna(r.get("Recommend")) else str(r.get("Recommend")).strip()
            if t and rec:
                recommend_map[t] = rec

    # PRESET
    preset = pd.read_excel(path, sheet_name="PRESET", engine="openpyxl", skiprows=2)
    if "Selected" not in preset.columns:
        raise ValueError("control.xlsx PRESET: 'Selected' 列がありません。")
    preset["SelectedBool"] = preset["Selected"].apply(_as_enabled)
    selected_rows = preset[preset["SelectedBool"] == True]
    row = selected_rows.iloc[0] if len(selected_rows) else preset.iloc[0]

    params = {
        "RSI_ENTRY": float(row.get("RSI_ENTRY", DEFAULT_PARAMS["RSI_ENTRY"])),
        "RSI_EXIT": float(row.get("RSI_EXIT", DEFAULT_PARAMS["RSI_EXIT"])),
        "PF_FILTER": float(row.get("PF_FILTER", DEFAULT_PARAMS["PF_FILTER"])),
    }

    # SETTING（旧GLOBAL互換。SCAN設定・入出力設定）
    g: Dict[str, str] = {}
    for sheet in (SETTING_SHEET_PRIMARY, SETTING_SHEET_LEGACY):
        try:
            df = pd.read_excel(path, sheet_name=sheet, engine="openpyxl", skiprows=2)
            df = df.dropna(subset=["Key", "Value"])
            g = {str(k).strip(): str(v).strip() for k, v in zip(df["Key"], df["Value"])}
            if g:
                break
        except Exception:
            continue
    # UNIVERSE設定の安全装置（COUNTRY/EXCHANGE整合）
    country, exchange, changed = _validate_universe_settings(g)
    if changed:
        logging.info(f"[SETTING] EXCHANGE auto-fixed for COUNTRY={country}: EXCHANGE={exchange}")
        # 可能なら control.xlsx にも書き戻す（開いてたらスキップ）
        _try_write_setting_value(path, "EXCHANGE", exchange)


    
    # PROFILE（ワンクリック設定）を適用
    profile, prof_changed = _apply_profile_presets(g)
    if prof_changed:
        logging.info(f"[SETTING] PROFILE applied: {profile}")
# 追加オプション（未設定でも動く）
    auto_import_txt = str(g.get("AUTO_IMPORT_TICKERS_TXT", "ON")).strip().upper() in ("ON", "TRUE", "1", "YES", "Y")
    try:
        auto_append_topn = int(float(str(g.get("AUTO_APPEND_TOPN", "0")).strip()))
    except Exception:
        auto_append_topn = 0

    timeframe = g.get("TIMEFRAME", TIMEFRAME)
    interval = g.get("INTERVAL", INTERVAL)

    scan_mode = str(g.get("SCAN_MODE", "OFF")).strip().upper() in ("ON", "TRUE", "1", "Y", "YES")
    def _to_int(key: str, default: int) -> int:
        try:
            v = str(g.get(key, str(default))).strip()
            if not v:
                return default
            return max(1, int(float(v)))
        except Exception:
            return default

    scan_max = _to_int("SCAN_MAX_TICKERS", 300)
    scan_topk = _to_int("SCAN_TOPK_SHEETS", 30)
    scan_show_topn = _to_int("SCAN_SHOW_TOPN", 200)  # SUMMARYに表示する上位N（重くしないため）

    show_only_green = str(g.get("SHOW_ONLY_GREEN", "OFF")).strip().upper() in ("ON", "TRUE", "1", "Y", "YES")

    # 出力UX
    auto_open_output = str(g.get("AUTO_OPEN_OUTPUT", "ON")).strip().upper() in ("ON", "TRUE", "1", "Y", "YES")
    output_keep_latest_n = _to_int("OUTPUT_KEEP_LATEST_N", 3)

    # TICKER_LIST（スクリーニング対象のプール）
    ticker_list: List[str] = []
    try:
        tl = pd.read_excel(path, sheet_name="TICKER_LIST", engine="openpyxl", skiprows=1, dtype={"Ticker": str})
        if "Ticker" in tl.columns:
            ticker_list = [str(x).strip() for x in tl["Ticker"].dropna().tolist() if str(x).strip()]
    except Exception:
        ticker_list = []

    
    # ユニバース自動生成（入力ゼロ化）
    # UNIVERSE_MODE != MANUAL の場合は、TICKER_LIST を自動生成したユニバースで置き換える
    uni_mode = str(g.get("UNIVERSE_MODE", "MANUAL")).strip().upper()
    uni_meta: Dict[str, Any] = {"universe_mode": "MANUAL", "universe_size": 0, "cache_hit": False, "cache_age_sec": None, "country": "", "exchange": ""}
    if uni_mode and uni_mode != "MANUAL":
        try:
            uni_list, uni_meta = build_universe_list(g)
            if uni_list:
                ticker_list = uni_list
                # ユニバースは大量になりやすいので、SCAN相当の扱いにする（既存の重さ対策を活かす）
                scan_mode = True
                logging.info(f"[UNIVERSE] mode={uni_meta.get('universe_mode')} country={uni_meta.get('country')} exchange={uni_meta.get('exchange')} size={len(uni_list)} cache_hit={uni_meta.get('cache_hit')}")
            else:
                logging.warning("[UNIVERSE] enabled but got empty list -> fallback to MANUAL (TICKER_LIST/Enabled)")
        except Exception as e:
            logging.warning(f"[UNIVERSE] build failed -> fallback to MANUAL: {e}")

# 対象銘柄の決定
    tickers = enabled_tickers
    if scan_mode:
        # まず TICKER_LIST（無ければ Enabled）
        tickers = ticker_list[:scan_max] if ticker_list else enabled_tickers[:scan_max]

    if not tickers:
        if scan_mode:
            raise ValueError("control.xlsx: SCAN_MODE=ON ですが、TICKER_LIST も SETTINGS(☑) も空です。")
        raise ValueError("control.xlsx SETTINGS: Enabled が ☑ の銘柄がありません。")

    scan_cfg: Dict[str, Any] = {
        "SCAN_MODE": scan_mode,
        "SCAN_MAX_TICKERS": scan_max,
        "SCAN_TOPK_SHEETS": scan_topk,
        "SCAN_SHOW_TOPN": scan_show_topn,
        "SHOW_ONLY_GREEN": show_only_green,
        "TOTAL_TICKER_LIST": len(ticker_list),
        "TOTAL_ENABLED": len(enabled_tickers),
        "AUTO_IMPORT_TICKERS_TXT": auto_import_txt,
        "AUTO_APPEND_TOPN": auto_append_topn,
        "AUTO_OPEN_OUTPUT": auto_open_output,
        "OUTPUT_KEEP_LATEST_N": output_keep_latest_n,
        "UNIVERSE_MODE": uni_meta.get("universe_mode", "MANUAL"),
        "UNIVERSE_COUNTRY": uni_meta.get("country", ""),
        "UNIVERSE_EXCHANGE": uni_meta.get("exchange", ""),
        "UNIVERSE_SIZE": int(uni_meta.get("universe_size", 0) or 0),
        "UNIVERSE_CACHE_HIT": bool(uni_meta.get("cache_hit", False)),
        "UNIVERSE_CACHE_AGE_SEC": uni_meta.get("cache_age_sec", None),
    }

    return tickers, params, timeframe, interval, name_map, recommend_map, scan_cfg, ticker_list


# ==============================
# データ取得/銘柄名
# ==============================
@lru_cache(maxsize=512)
def get_ticker_name_from_yf(ticker: str) -> str:
    """
    yfinance の info から銘柄名を取得（失敗したら空文字）
    """
    try:
        info = yf.Ticker(ticker).info or {}
        name = info.get("shortName") or info.get("longName") or ""
        name = str(name).strip()
        return name
    except Exception:
        return ""


@lru_cache(maxsize=256)
def fetch_stock_data(ticker: str, timeframe: str, interval: str) -> pd.DataFrame:
    logging.info(f"[FETCH] {ticker} period={timeframe} interval={interval}")

    df = yf.download(
        ticker,
        period=timeframe,
        interval=interval,
        progress=False,
        group_by="column",
    )

    if df is None or df.empty:
        raise ValueError(f"No data: {ticker}")

    if isinstance(df.columns, pd.MultiIndex):
        df.columns = df.columns.get_level_values(0)

    df = df.reset_index()

    # Date列が文字化け/数値化しないように、必ずdatetimeに揃える（tzが付いていたら外す）
    df["Date"] = pd.to_datetime(df["Date"], errors="coerce")
    try:
        if getattr(df["Date"].dt, "tz", None) is not None:
            df["Date"] = df["Date"].dt.tz_convert(None)
    except Exception:
        pass

    required = {"Date", "Open", "High", "Low", "Close", "Volume"}
    missing = required - set(df.columns)
    if missing:
        raise KeyError(f"{ticker}: missing columns {missing}. Got columns: {list(df.columns)[:20]}")

    return df


# ==============================
# 指標 + 売買ロジック + バックテスト
# ==============================
def add_indicators(df: pd.DataFrame, params: Dict[str, float]) -> pd.DataFrame:
    df = df.copy()
    if "Close" not in df.columns:
        raise KeyError("Close column not found")

    for w in MA_WINDOWS:
        df[f"MA{w}"] = df["Close"].rolling(w).mean()

    delta = df["Close"].diff()
    gain = delta.clip(lower=0)
    loss = -delta.clip(upper=0)
    avg_gain = gain.rolling(14).mean()
    avg_loss = loss.rolling(14).mean()
    rs = avg_gain / avg_loss
    df["RSI"] = (100 - (100 / (1 + rs))).fillna(50)

    ema12 = df["Close"].ewm(span=12, adjust=False).mean()
    ema26 = df["Close"].ewm(span=26, adjust=False).mean()
    df["MACD"] = ema12 - ema26
    df["MACD_SIGNAL"] = df["MACD"].ewm(span=9, adjust=False).mean()

    df["GOLDEN_CROSS"] = (df["MA5"] > df["MA25"]) & (df["MA5"].shift(1) <= df["MA25"].shift(1))
    df["DEAD_CROSS"] = (df["MA5"] < df["MA25"]) & (df["MA5"].shift(1) >= df["MA25"].shift(1))

    rsi_entry = float(params.get("RSI_ENTRY", 40))
    rsi_exit = float(params.get("RSI_EXIT", 65))

    df["ENTRY_SIGNAL"] = (df["RSI"] < rsi_entry) & (df["MACD"] > df["MACD_SIGNAL"]) & (df["GOLDEN_CROSS"])
    df["EXIT_SIGNAL"] = (df["RSI"] > rsi_exit) | (df["MACD"] < df["MACD_SIGNAL"]) | (df["DEAD_CROSS"])
    df.loc[df["ENTRY_SIGNAL"], "EXIT_SIGNAL"] = False

    closes = pd.to_numeric(df["Close"], errors="coerce").to_numpy()
    entry = df["ENTRY_SIGNAL"].fillna(False).to_numpy(dtype=bool)
    exit_ = df["EXIT_SIGNAL"].fillna(False).to_numpy(dtype=bool)

    position = False
    entry_price = 0.0
    pnl_list: List[float] = []

    for i in range(len(df)):
        c = closes[i]
        if pd.isna(c):
            pnl_list.append(0.0)
            continue

        if (not position) and entry[i]:
            position = True
            entry_price = float(c)
            pnl_list.append(0.0)
        elif position and exit_[i]:
            position = False
            pnl_list.append((float(c) - entry_price) / entry_price if entry_price else 0.0)
            entry_price = 0.0
        else:
            pnl_list.append(0.0)

    df["TRADE_PNL"] = pnl_list
    df["CUM_PNL"] = df["TRADE_PNL"].cumsum()

    trades = df.loc[df["TRADE_PNL"] != 0, "TRADE_PNL"]
    wins = trades[trades > 0]
    losses = trades[trades < 0]

    win_rate = (len(wins) / len(trades)) if len(trades) else 0.0
    pf = (wins.sum() / abs(losses.sum())) if len(losses) else float("inf")

    drawdown = df["CUM_PNL"] - df["CUM_PNL"].cummax()
    max_dd = float(drawdown.min()) if len(drawdown) else 0.0

    df.attrs["STATS"] = {
        "TRADES": int(len(trades)),
        "WIN_RATE": float(win_rate),
        "PF": float(pf) if pf != float("inf") else float("inf"),
        "MAX_DD": max_dd,
    }

    return df


# ==============================
# Excel出力（UI）
# ==============================
def _safe_excel_cell(v: Any):
    if v is None:
        return ""
    if pd.isna(v):
        return ""
    if isinstance(v, (float, int)) and not isinstance(v, bool):
        if isinstance(v, float) and (math.isinf(v) or math.isnan(v)):
            return "∞" if math.isinf(v) else ""
    return v


def _clean_sheet_name(name: str) -> str:
    # Excel禁止文字: : \ / ? * [ ]
    n = re.sub(r"[:\\/?*\[\]]", "_", name)
    n = n.strip()
    return n[:31] if n else "SHEET"


def sheet_name_for_ticker(ticker: str) -> str:
    return _clean_sheet_name(ticker)


def write_excel_with_charts(all_data: Dict[str, pd.DataFrame], params: Dict[str, float], name_map: Dict[str, str], recommend_map: Dict[str, str], control_path: Path, scan_cfg: Dict[str, Any]) -> Path:
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    path = OUTPUT_DIR / f"stock_charts_{ts}.xlsx"
    logging.info(f"[EXCEL] write -> {path}")

    pf_filter = float(params.get("PF_FILTER", 0.0))

    scan_cfg = scan_cfg or {}
    scan_mode = bool(scan_cfg.get("SCAN_MODE", False))
    show_only_green = bool(scan_cfg.get("SHOW_ONLY_GREEN", False))
    scan_topk_sheets = int(scan_cfg.get("SCAN_TOPK_SHEETS", 999999))
    scan_show_topn = int(scan_cfg.get("SCAN_SHOW_TOPN", 200))

    summary_rows = []
    for ticker, df in all_data.items():
        latest = df.iloc[-1]
        stats = df.attrs.get("STATS", {})

        # 名前：control優先→yfinance→空ならticker
        name = name_map.get(ticker, "") or get_ticker_name_from_yf(ticker) or ticker

        # ---- 状態/理由/スコア（A: 一目で判断できる表示） ----
        entry_flag = bool(latest.get("ENTRY_SIGNAL", False))
        exit_flag = bool(latest.get("EXIT_SIGNAL", False))
        rsi_v = float(latest.get("RSI", 50.0)) if pd.notna(latest.get("RSI", 50.0)) else 50.0
        pf_v = stats.get("PF", 0.0)
        gc = bool(latest.get("GOLDEN_CROSS", False))
        dc = bool(latest.get("DEAD_CROSS", False))

        # status はスコア確定後に（A: 判断を色+短文に寄せる）
        status = ""

        # 理由（短文）
        reasons = []
        if entry_flag:
            reasons.append(f"RSI{rsi_v:.0f}低め")
            reasons.append("MACD↑")
            if gc:
                reasons.append("GC")
        elif exit_flag:
            if rsi_v >= float(params.get("RSI_EXIT", 65)):
                reasons.append(f"RSI{rsi_v:.0f}高め")
            reasons.append("MACD↓")
            if dc:
                reasons.append("DC")
        else:
            reasons.append("条件不足")

        reason = " / ".join(reasons)

        # スコア（0-100の参考値：見やすさ優先）
        score = 50.0
        score += 25.0 if entry_flag else 0.0
        score -= 25.0 if exit_flag else 0.0

        # RSI（低いほど買い寄り、高いほど売り寄り）
        rsi_entry_th = float(params.get("RSI_ENTRY", 40))
        rsi_exit_th = float(params.get("RSI_EXIT", 65))
        if rsi_v <= rsi_entry_th:
            score += 10.0
        elif rsi_v >= rsi_exit_th:
            score -= 10.0

        # PF（∞は上限ボーナス）
        try:
            pf_f = float(pf_v)
            if math.isinf(pf_f):
                score += 10.0
            else:
                score += max(-10.0, min(10.0, (pf_f - 1.0) * 10.0))
        except Exception:
            pass

        score += 5.0 if gc else 0.0
        score -= 5.0 if dc else 0.0
        score = max(0.0, min(100.0, score))
        score_i = int(round(score))
        # ---- A: スコア表示（色 + 数字 + 感情ワード） ----
        if score_i >= 80:
            s_icon, s_txt = "🟢", "かなり強い"
        elif score_i >= 60:
            s_icon, s_txt = "🟢", "強め"
        elif score_i >= 40:
            s_icon, s_txt = "🟡", "様子見"
        elif score_i >= 20:
            s_icon, s_txt = "🔴", "弱い"
        else:
            s_icon, s_txt = "🔴", "かなり弱い"

        score_label = f"{s_icon} {score_i}｜{s_txt}"
        # 見出し用ステータス（売買ワードは出さない）
        status = f"{s_icon} {s_txt if score_i >= 40 else '注意'}"

        summary_rows.append({
            "Ticker": ticker,
            "Name": name,
            "Recommend": recommend_map.get(ticker, ""),
            "Status": status,
            "Reason": reason,
            "Score": score_label,
            "ScoreNum": score_i,
            "Entry": entry_flag,
            "Exit": exit_flag,
            "PF": stats.get("PF", 0.0),
            "WinRate(%)": round(float(stats.get("WIN_RATE", 0.0)) * 100, 1),
            "TotalPnL(%)": round(float(df["TRADE_PNL"].sum()) * 100, 1),
            "MaxDD(%)": round(float(stats.get("MAX_DD", 0.0)) * 100, 1),
            "Trades": int(stats.get("TRADES", 0)),
        })

    summary_df = pd.DataFrame(summary_rows)

    # 表示順：Entry True を上に（ワクワク感） + 推し（⭐→🟡）
    summary_df["_entry_sort"] = summary_df["Entry"].astype(int) * -1
    summary_df["_rec_sort"] = summary_df["Recommend"].map({"⭐": -2, "🟡": -1}).fillna(0).astype(int)
    summary_df = summary_df.sort_values(by=["_entry_sort", "_rec_sort", "ScoreNum", "PF"], ascending=[True, True, False, False]).drop(columns=["_entry_sort", "_rec_sort"])

    # ---- control.xlsx へ自動銘柄追加（AUTO_APPEND_TOPN） ----
    # ログと挙動が分かりやすいよう、フィルタ前の summary_df を使う
    try:
        safe_auto_append_topn(control_path, summary_df, scan_cfg)
    except Exception:
        logging.exception("[CONTROL] AUTO_APPEND_TOPN failed (non-fatal)")


    # ---- パフォーマンス成熟度（A: 数値を読ませないための前段）----
    def _perf_status_simple(trades: Any) -> str:
        try:
            t = int(float(trades))
        except Exception:
            t = 0
        if t <= 0:
            return "⚪ 未成立（取引0）"
        if t < 3:
            return "🟡 少なめ（参考）"
        return "🟢 参考OK"

    summary_df["PerfStatus"] = summary_df["Trades"].apply(_perf_status_simple)

    total_n = len(summary_df)
    summary_view = summary_df.head(scan_show_topn).copy() if scan_mode else summary_df

    # 表示対象にも PerfStatus を持たせる
    if "PerfStatus" not in summary_view.columns:
        summary_view["PerfStatus"] = summary_view["Trades"].apply(_perf_status_simple)

    # 🟢だけ残す（成熟したパフォーマンスのみ）
    if show_only_green:
        summary_view = summary_view.loc[summary_view["PerfStatus"].astype(str).str.startswith("🟢")].copy()

    decision_df = summary_view.loc[:, ["Ticker", "Name", "Recommend", "Status", "Reason", "Score", "Entry", "Exit"]].copy()
    perf_raw_df = summary_view.loc[:, ["Ticker", "Name", "PF", "WinRate(%)", "MaxDD(%)", "TotalPnL(%)", "Trades"]].copy()

    def _perf_status(trades: int) -> str:
        # 取引回数が少ないと統計的にほぼ意味がないので、まずは“状態”として見せる
        if trades <= 0:
            return "⚪ 未成立（取引0）"
        if trades < 3:
            return "🟡 少なめ（参考）"
        return "🟢 参考OK"

    def _as_disp(row: pd.Series) -> pd.Series:
        trades = int(row.get("Trades", 0) or 0)
        row_out = row.copy()
        row_out["PerfStatus"] = _perf_status(trades)

        # 取引が成立していない（または少なすぎる）ときは、数値を読ませない
        if trades <= 0:
            row_out["PF"] = "—"
            row_out["WinRate(%)"] = "—"
            row_out["MaxDD(%)"] = "—"
            row_out["TotalPnL(%)"] = "—"
        return row_out

    perf_df = perf_raw_df.apply(_as_disp, axis=1)
    # 空データ（該当なし）のとき apply だと列が増えない場合があるので保険
    if isinstance(perf_df, pd.Series):
        perf_df = perf_df.to_frame().T
    if "PerfStatus" not in perf_df.columns:
        perf_df = perf_raw_df.copy()
        perf_df["PerfStatus"] = perf_df["Trades"].apply(_perf_status)
        for col in ["PF", "WinRate(%)", "MaxDD(%)", "TotalPnL(%)"]:
            perf_df[col] = "—"
        perf_df = perf_df.loc[:, ["Ticker", "Name", "PerfStatus", "PF", "WinRate(%)", "MaxDD(%)", "TotalPnL(%)", "Trades"]].copy()

    def _pf_ok(x):
        try:
            if x is None or pd.isna(x):
                return False
            x = float(x)
            if math.isinf(x):
                return True
            return x >= pf_filter
        except Exception:
            return False

    picks_df = summary_df.loc[(summary_df["Entry"] == True) & (summary_df["PF"].apply(_pf_ok)), [
        "Ticker", "Name", "Recommend", "PerfStatus", "Status", "Reason", "Score", "Entry", "Exit", "PF", "WinRate(%)", "TotalPnL(%)", "MaxDD(%)", "Trades"
    ]].copy()

    if show_only_green:
        picks_df = picks_df.loc[picks_df["PerfStatus"].astype(str).str.startswith("🟢")].copy()

    if scan_mode and len(picks_df) > scan_show_topn:
        picks_df = picks_df.head(scan_show_topn).copy()


    # TODAYPICKS: 見つけやすい名前を正にして、互換でTODAY_PICKSも出す
    PICKS_SHEETS = ["TODAYPICKS", "TODAY_PICKS"]

    with pd.ExcelWriter(path, engine="xlsxwriter", date_format="yyyy-mm-dd", datetime_format="yyyy-mm-dd") as writer:
        wb = writer.book

        # --------- 画面設計（全体を大きく）---------
        fmt_title = add_fmt(wb, {"bold": True, "font_size": 20})
        fmt_subtitle = add_fmt(wb, {"bold": True, "font_size": 14, "font_color": "#475569"})
        fmt_section = add_fmt(wb, {"bold": True, "font_size": 15, "bg_color": "#111827", "font_color": "white", "align": "left", "valign": "vcenter"})
        fmt_header = add_fmt(wb, {"bold": True, "font_size": 13, "bg_color": "#E5E7EB", "bottom": 1})
        fmt_cell = add_fmt(wb, {"font_size": 12, "bottom": 1})
        fmt_zebra = add_fmt(wb, {"font_size": 12, "bg_color": "#F8FAFC", "bottom": 1})
        fmt_link = add_fmt(wb, {"font_color": "#2563EB", "underline": 1, "font_size": 12})
        fmt_pf = add_fmt(wb, {"font_size": 12, "bottom": 1, "num_format": "0.00"})
        fmt_pct = add_fmt(wb, {"font_size": 12, "bottom": 1, "num_format": "0.0"})
        fmt_int = add_fmt(wb, {"font_size": 12, "bottom": 1, "num_format": "0"})
        fmt_date = add_fmt(wb, {"font_size": 12, "bottom": 1, "num_format": "yyyy-mm-dd"})
        fmt_entry = add_fmt(wb, {"bold": True, "font_size": 12, "bg_color": "#DCFCE7", "bottom": 1})
        fmt_exit = add_fmt(wb, {"bold": True, "font_size": 12, "bg_color": "#FEE2E2", "bottom": 1})

        # PARAMS（採用値）
        params_df = pd.DataFrame({"PARAM": list(params.keys()), "VALUE": list(params.values())})
        params_df.to_excel(writer, sheet_name="PARAMS", index=False)
        ws = writer.sheets["PARAMS"]
        ws.hide_gridlines(2)
        ws.set_zoom(145)
        ws.set_column(0, 0, 16)
        ws.set_column(1, 1, 10)
        ws.freeze_panes(1, 0)

        # SUMMARY（ダッシュボード）
        pd.DataFrame({"_": []}).to_excel(writer, sheet_name="SUMMARY", index=False)
        ws = writer.sheets["SUMMARY"]
        ws.hide_gridlines(2)
        ws.set_zoom(150)

        ws.set_row(0, 30)
        ws.set_row(1, 26)

        ws.write(0, 0, "Stock Dashboard", fmt_title)
        subtitle = f"PF_FILTER = {pf_filter} / Generated: {datetime.now().strftime('%Y-%m-%d %H:%M')}"
        if scan_mode:
            subtitle += f" / SCAN: show top {scan_show_topn} (detail top {scan_topk_sheets})"
        ws.write(1, 0, subtitle, fmt_subtitle)
        # ---- HUD: ユニバース/キャッシュ/負荷（A: 一目で分かる） ----
        uni_mode = str(scan_cfg.get("UNIVERSE_MODE", "MANUAL"))
        uni_country = str(scan_cfg.get("UNIVERSE_COUNTRY", ""))
        uni_ex = str(scan_cfg.get("UNIVERSE_EXCHANGE", ""))
        uni_size = int(scan_cfg.get("UNIVERSE_SIZE", 0) or 0)
        cache_hit = bool(scan_cfg.get("UNIVERSE_CACHE_HIT", False))
        cache_age = scan_cfg.get("UNIVERSE_CACHE_AGE_SEC", None)

        scan_max_t = int(scan_cfg.get("SCAN_MAX_TICKERS", 300) or 300)
        scan_topk = int(scan_cfg.get("SCAN_TOPK_SHEETS", 30) or 30)
        interval_ = str(scan_cfg.get("INTERVAL", params.get("INTERVAL", "1d")))
        tf_ = str(scan_cfg.get("TIMEFRAME", params.get("TIMEFRAME", "2y")))

        # 簡易負荷メーター（体感ベース）
        # tickers と topk を主に見る
        load_score = scan_max_t + scan_topk * 10
        if interval_.lower() != "1d":
            load_score += 200  # 週足などは軽いが、ここでは同等として扱う
        if load_score <= 800:
            load_icon, load_txt = "🟢", "軽い"
        elif load_score <= 2200:
            load_icon, load_txt = "🟡", "ふつう"
        else:
            load_icon, load_txt = "🔴", "重い"

        cache_txt = "HIT" if cache_hit else "MISS"
        if cache_age is None:
            cache_age_txt = "-"
        else:
            try:
                sec = float(cache_age)
                if sec < 3600:
                    cache_age_txt = f"{int(sec//60)}m"
                elif sec < 86400:
                    cache_age_txt = f"{int(sec//3600)}h"
                else:
                    cache_age_txt = f"{int(sec//86400)}d"
            except Exception:
                cache_age_txt = "-"

        hud = (
            f"🌍 ユニバース: {uni_mode} {uni_country}/{uni_ex}  |  母集団 {uni_size}  |  cache {cache_txt}({cache_age_txt})\n"
            f"⚡ SCAN負荷（予測）: {load_icon} {load_txt}  |  MAX={scan_max_t} / 詳細={scan_topk}  |  {tf_}・{interval_}"
        )
        ws.set_row(2, 46)
        ws.merge_range(2, 0, 2, 7, hud, add_fmt(wb, {"font_size": 12, "bg_color": "#EEF2FF", "font_color": "#111827", "text_wrap": True, "valign": "vcenter"}))

        # ---- UX: 使い方（Aのゴール：数値を読ませない） ----
        ws.set_row(3, 54)
        help_text = (
            "見方：上から順に『今日の判断』→（必要なら）『パフォーマンス』\n"
            "🟢=今見る／🔴=注意　｜　スコアは参考、右の一言（理由）を主役にする\n"
            "パフォーマンスは『🟢 参考OK』だけ読む（⚪/🟡 は未成熟なのでスキップ）\n"
            "Tickerをクリックすると個別チャートへ"
        )
        ws.merge_range(3, 0, 3, 7, help_text, add_fmt(wb, {"font_size": 12, "bg_color": "#F8FAFC", "font_color": "#111827", "text_wrap": True, "valign": "vcenter"}))

        # ナビ
        ws.write_url(0, 8, "internal:'TODAYPICKS'!A1", fmt_link, string="▶ TODAYPICKS")
        ws.write_url(1, 8, "internal:'PARAMS'!A1", fmt_link, string="▶ PARAMS")

        # 列幅（見やすさ）
        ws.set_column(0, 0, 14)  # Ticker
        ws.set_column(1, 1, 30)  # Name
        ws.set_column(2, 2, 8)   # Recommend
        ws.set_column(3, 3, 14)  # Status
        ws.set_column(4, 4, 30)  # Reason
        ws.set_column(5, 5, 10)  # Score
        ws.set_column(6, 7, 10)  # Entry/Exit
        ws.set_column(7, 12, 12)  # metrics

        def write_table(ws, start_row, start_col, df_table: pd.DataFrame, col_fmts: Dict[str, object], link_ticker: bool = False):
            ws.set_row(start_row, 20)
            for j, c in enumerate(df_table.columns):
                jp = JP_HEADERS.get(c, c)
                ws.write(start_row, start_col + j, jp, fmt_header)
                if c in HEADER_COMMENTS:
                    ws.write_comment(start_row, start_col + j, HEADER_COMMENTS[c], {"x_scale": 1.2, "y_scale": 1.2})

            for i, (_, r) in enumerate(df_table.iterrows(), start=1):
                row_fmt_default = fmt_zebra if (i % 2 == 0) else fmt_cell
                ws.set_row(start_row + i, 18)
                for j, c in enumerate(df_table.columns):
                    v = _safe_excel_cell(r[c])
                    fmt = col_fmts.get(c, row_fmt_default)

                    if link_ticker and c == "Ticker":
                        sheet = sheet_name_for_ticker(str(v))
                        ws.write_url(start_row + i, start_col + j, f"internal:'{sheet}'!A1", fmt_link, string=str(v))
                    else:
                        ws.write(start_row + i, start_col + j, v, fmt)

        r = 4
        ws.merge_range(r, 0, r, 7, "今日の判断（Tickerクリックで詳細へ）", fmt_section)
        ws.set_row(r, 22)
        r += 1
        write_table(ws, r, 0, decision_df, {"Ticker": fmt_cell, "Name": fmt_cell, "Recommend": fmt_cell, "Status": fmt_cell, "Reason": fmt_cell, "Score": fmt_cell, "Entry": fmt_cell, "Exit": fmt_cell}, link_ticker=True)

        # フィルタ（並び替えしやすく）
        ws.autofilter(r, 0, r + len(decision_df), len(decision_df.columns) - 1)

        start_body = r + 1
        end_body = r + len(decision_df)
        # 状態/Entry/Exit に色（列位置は decision_df の順番に依存）
        # Status: 🟢 / 🔴
        ws.conditional_format(start_body, 3, end_body, 3, {"type": "text", "criteria": "begins with", "value": "🟢", "format": fmt_entry})
        ws.conditional_format(start_body, 3, end_body, 3, {"type": "text", "criteria": "begins with", "value": "🔴", "format": fmt_exit})
        # Entry/Exit: True
        ws.conditional_format(start_body, 7, end_body, 7, {"type": "cell", "criteria": "==", "value": True, "format": fmt_entry})
        ws.conditional_format(start_body, 7, end_body, 7, {"type": "cell", "criteria": "==", "value": True, "format": fmt_exit})

        r = end_body + 2

        # ナビ：パフォーマンスへジャンプ
        ws.write_url(0, 10, f"internal:'SUMMARY'!A{r+1}", fmt_link, string="▶ パフォーマンス")

        ws.merge_range(r, 0, r, 7, "パフォーマンス（参考）", fmt_section)
        ws.set_row(r, 22)
        r += 1
        write_table(
            ws, r, 0, perf_df,
            {"Ticker": fmt_cell, "Name": fmt_cell, "PerfStatus": fmt_cell, "PF": fmt_cell, "WinRate(%)": fmt_cell, "MaxDD(%)": fmt_cell, "TotalPnL(%)": fmt_cell, "Trades": fmt_int},
            link_ticker=True
        )
        # 検証状況でパッと判断（数値を読ませない）
        perf_start = r + 1
        perf_end = r + len(perf_df)
        # PerfStatus列は2列目（Ticker=0, Name=1, PerfStatus=2）
        ws.conditional_format(perf_start, 2, perf_end, 2, {"type": "text", "criteria": "begins with", "value": "🟢", "format": fmt_entry})
        ws.conditional_format(perf_start, 2, perf_end, 2, {"type": "text", "criteria": "begins with", "value": "🟡", "format": add_fmt(wb, {"bold": True, "font_size": 12, "bg_color": "#FEF9C3", "bottom": 1})})
        ws.conditional_format(perf_start, 2, perf_end, 2, {"type": "text", "criteria": "begins with", "value": "⚪", "format": add_fmt(wb, {"font_size": 12, "bg_color": "#F1F5F9", "bottom": 1})})
        ws.autofilter(r, 0, r + len(perf_df), len(perf_df.columns) - 1)
        ws.freeze_panes(4, 0)

        # TODAYPICKS（互換で2シート作る）
        for sn in PICKS_SHEETS:
            picks_df.to_excel(writer, sheet_name=sn, index=False)
            wsp = writer.sheets[sn]
            wsp.hide_gridlines(2)
            wsp.set_zoom(155)
            wsp.set_column(0, 0, 14)  # Ticker
            wsp.set_column(1, 1, 30)  # Name
            wsp.set_column(2, 2, 8)   # Recommend
            wsp.set_column(3, 3, 14)  # Status
            wsp.set_column(4, 4, 30)  # Reason
            wsp.set_column(5, 5, 10)  # Score
            wsp.set_column(6, 7, 10)  # Entry/Exit
            wsp.set_column(8, 12, 12)  # metrics
            wsp.freeze_panes(1, 0)

            # ヘッダを日本語化（分かりやすさ最優先）
            for j, c in enumerate(picks_df.columns):
                jp = JP_HEADERS.get(c, c)
                wsp.write(0, j, jp, fmt_header)
                if c in HEADER_COMMENTS:
                    wsp.write_comment(0, j, HEADER_COMMENTS[c], {"x_scale": 1.2, "y_scale": 1.2})


            # タイトル
            wsp.set_row(0, 26)
            wsp.write_url(0, 9, "internal:'SUMMARY'!A1", fmt_link, string="◀ SUMMARY")

            # 空でも「見えない」問題を潰す
            if len(picks_df) == 0:
                wsp.set_row(2, 24)
                wsp.write(2, 0, "本日は該当なし。PRESETで RSI / PF_FILTER を調整してみて。", fmt_cell)
                wsp.autofilter(0, 0, 1, max(len(picks_df.columns) - 1, 0))
            else:
                # Ticker列をリンク化（Nameも見やすく）
                for i in range(len(picks_df)):
                    ticker = str(picks_df.iloc[i]["Ticker"])
                    sheet = sheet_name_for_ticker(ticker)
                    row = i + 1
                    zebra_fmt = fmt_zebra if (row % 2 == 0) else fmt_cell
                    wsp.set_row(row, 18)
                    wsp.write_url(row, 0, f"internal:'{sheet}'!A1", fmt_link, string=ticker)
                    # Name〜
                    for j, c in enumerate(picks_df.columns[1:], start=1):
                        v = _safe_excel_cell(picks_df.iloc[i][c])
                        if c == "PF":
                            fmt = fmt_pf
                        elif c.endswith("(%)"):
                            fmt = fmt_pct
                        elif c == "Trades":
                            fmt = fmt_int
                        else:
                            fmt = zebra_fmt
                        wsp.write(row, j, v, fmt)

            # 条件付き書式：状態 / 買い / 売り
            wsp.conditional_format(1, 3, len(picks_df), 3, {"type": "text", "criteria": "begins with", "value": "🟢", "format": fmt_entry})
            wsp.conditional_format(1, 3, len(picks_df), 3, {"type": "text", "criteria": "begins with", "value": "🔴", "format": fmt_exit})
            wsp.conditional_format(1, 7, len(picks_df), 7, {"type": "cell", "criteria": "==", "value": True, "format": fmt_entry})
            wsp.conditional_format(1, 7, len(picks_df), 7, {"type": "cell", "criteria": "==", "value": True, "format": fmt_exit})
            wsp.autofilter(0, 0, len(picks_df), len(picks_df.columns) - 1)

        # 個別銘柄シート + チャート（SCAN_MODE時は上位だけ作る）
        detail_tickers = set(summary_df["Ticker"].head(scan_topk_sheets).tolist()) if scan_mode else set(all_data.keys())

        for ticker, df in all_data.items():
            if ticker not in detail_tickers:
                continue

            sheet = sheet_name_for_ticker(ticker)
            df.to_excel(writer, sheet_name=sheet, index=False)
            ws = writer.sheets[sheet]
            ws.hide_gridlines(2)
            ws.set_zoom(130)
            ws.freeze_panes(1, 0)

            ws.set_column(0, 0, 14, fmt_date)
            ws.set_column(1, 12, 12)
            ws.set_column(13, 13, 2)
            ws.write_url(0, 14, "internal:'SUMMARY'!A1", fmt_link, string="◀ SUMMARY")
            ws.write_url(1, 14, "internal:'TODAYPICKS'!A1", fmt_link, string="▶ TODAYPICKS")

            date_col = 0
            close_col = df.columns.get_loc("Close")

            chart = wb.add_chart({"type": "line"})
            chart.add_series({"name": "Close", "categories": [sheet, 1, date_col, len(df), date_col], "values": [sheet, 1, close_col, len(df), close_col]})
            for w in MA_WINDOWS:
                col = df.columns.get_loc(f"MA{w}")
                chart.add_series({"name": f"MA{w}", "categories": [sheet, 1, date_col, len(df), date_col], "values": [sheet, 1, col, len(df), col]})
            chart.set_title({"name": f"{ticker} Price"})
            chart.set_legend({"position": "bottom"})
            ws.insert_chart("J2", chart, {"x_scale": 1.6, "y_scale": 1.6})

            rsi_chart = wb.add_chart({"type": "line"})
            rsi_col = df.columns.get_loc("RSI")
            rsi_chart.add_series({"name": "RSI", "categories": [sheet, 1, date_col, len(df), date_col], "values": [sheet, 1, rsi_col, len(df), rsi_col]})
            rsi_chart.set_y_axis({"min": 0, "max": 100})
            rsi_chart.set_title({"name": "RSI"})
            ws.insert_chart("J20", rsi_chart, {"x_scale": 1.6, "y_scale": 1.0})

            macd_chart = wb.add_chart({"type": "line"})
            macd_col = df.columns.get_loc("MACD")
            sig_col = df.columns.get_loc("MACD_SIGNAL")
            macd_chart.add_series({"name": "MACD", "categories": [sheet, 1, date_col, len(df), date_col], "values": [sheet, 1, macd_col, len(df), macd_col]})
            macd_chart.add_series({"name": "SIGNAL", "categories": [sheet, 1, date_col, len(df), date_col], "values": [sheet, 1, sig_col, len(df), sig_col]})
            macd_chart.set_title({"name": "MACD"})
            ws.insert_chart("J35", macd_chart, {"x_scale": 1.6, "y_scale": 1.0})
    return path


def write_html_report(all_data: Dict[str, pd.DataFrame], params: Dict[str, float], name_map: Dict[str, str], recommend_map: Dict[str, str], scan_cfg: Dict[str, Any], failures: List[Dict[str, str]]) -> Path:
    """
    HTMLダッシュボードを生成（ソート機能付き）
    """
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    path = OUTPUT_DIR / f"stock_dashboard_{ts}.html"
    
    # SUMMARYデータ生成（Excelと同じロジック）
    summary_rows = []
    for ticker, df in all_data.items():
        latest = df.iloc[-1]
        stats = df.attrs.get("STATS", {})
        
        name = name_map.get(ticker, "") or get_ticker_name_from_yf(ticker) or ticker
        
        entry_flag = bool(latest.get("ENTRY_SIGNAL", False))
        exit_flag = bool(latest.get("EXIT_SIGNAL", False))
        rsi_v = float(latest.get("RSI", 50.0)) if pd.notna(latest.get("RSI", 50.0)) else 50.0
        pf_v = stats.get("PF", 0.0)
        
        # スコア計算
        score = 50.0
        score += 25.0 if entry_flag else 0.0
        score -= 25.0 if exit_flag else 0.0
        
        rsi_entry_th = float(params.get("RSI_ENTRY", 40))
        rsi_exit_th = float(params.get("RSI_EXIT", 65))
        if rsi_v <= rsi_entry_th:
            score += 10.0
        elif rsi_v >= rsi_exit_th:
            score -= 10.0
        
        try:
            pf_f = float(pf_v)
            if math.isinf(pf_f):
                score += 10.0
            else:
                score += max(-10.0, min(10.0, (pf_f - 1.0) * 10.0))
        except:
            pass
        
        score = max(0.0, min(100.0, score))
        score_i = int(round(score))
        
        # ステータス
        if score_i >= 80:
            status = "🟢"
            status_text = "かなり強い"
        elif score_i >= 60:
            status = "🟢"
            status_text = "強め"
        elif score_i >= 40:
            status = "🟡"
            status_text = "様子見"
        elif score_i >= 20:
            status = "🔴"
            status_text = "弱い"
        else:
            status = "🔴"
            status_text = "かなり弱い"
        
        # 理由
        reasons = []
        if entry_flag:
            reasons.append(f"RSI{rsi_v:.0f}低め")
        elif exit_flag:
            reasons.append(f"RSI{rsi_v:.0f}高め")
        else:
            reasons.append("条件不足")
        
        reason = " / ".join(reasons)
        
        summary_rows.append({
            "ticker": ticker,
            "name": name,
            "status": status,
            "status_text": status_text,
            "score": score_i,
            "reason": reason,
            "pf": pf_v,
            "win_rate": round(float(stats.get("WIN_RATE", 0.0)) * 100, 1),
            "total_pnl": round(float(df["TRADE_PNL"].sum()) * 100, 1),
            "trades": int(stats.get("TRADES", 0)),
            "last_price": float(latest.get("Close", 0)),
            "rsi": rsi_v,
        })
    
    # 統計
    buy_signals = len([r for r in summary_rows if r["status"] == "🟢"])
    sell_signals = len([r for r in summary_rows if r["status"] == "🔴"])
    watch_signals = len([r for r in summary_rows if r["status"] == "🟡"])
    
    # テーブル行を生成
    rows_html = ""
    for r in summary_rows:
        # スコアの色分け
        if r["score"] >= 70:
            score_class = "high"
        elif r["score"] >= 50:
            score_class = "mid"
        else:
            score_class = "low"
        
        # PFの色分け
        try:
            pf_val = float(r["pf"])
            if math.isinf(pf_val):
                pf_display = "∞"
                pf_class = "good"
            else:
                pf_display = f"{pf_val:.2f}"
                pf_class = "good" if pf_val >= 1.0 else "bad"
        except:
            pf_display = "-"
            pf_class = ""
        
        rows_html += f"""
        <tr>
            <td class="status">{r["status"]}</td>
            <td class="ticker">{r["ticker"]}</td>
            <td>{r["name"]}</td>
            <td><span class="score {score_class}">{r["score"]}</span></td>
            <td class="{pf_class}">{pf_display}</td>
            <td>{r["win_rate"]:.1f}%</td>
            <td>{r["total_pnl"]:+.2f}%</td>
            <td>{r["trades"]}</td>
            <td>{r["last_price"]:.2f}</td>
            <td>{r["rsi"]:.1f}</td>
            <td>{r["reason"]}</td>
        </tr>
        """
    
    # 失敗リスト
    failures_html = ""
    if failures:
        failures_html = "<div class='failures'><h3>⚠️ データ取得失敗</h3><ul>"
        for f in failures[:20]:
            failures_html += f"<li>{f['ticker']}: {f['error']}</li>"
        if len(failures) > 20:
            failures_html += f"<li>... 他 {len(failures) - 20} 件</li>"
        failures_html += "</ul></div>"
    
    ts_display = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    
    html = f"""
<!DOCTYPE html>
<html lang="ja">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>株価分析ダッシュボード - {ts_display}</title>
    <style>
        :root {{
            --bg-primary: #0d1117;
            --bg-secondary: #161b22;
            --bg-card: #1c2128;
            --text-primary: #e6edf3;
            --text-secondary: #8b949e;
            --accent-blue: #58a6ff;
            --accent-green: #3fb950;
            --accent-red: #f85149;
            --accent-yellow: #d29922;
            --border: #30363d;
        }}
        
        * {{
            margin: 0;
            padding: 0;
            box-sizing: border-box;
        }}
        
        body {{
            font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Helvetica, Arial, sans-serif;
            background: var(--bg-primary);
            color: var(--text-primary);
            line-height: 1.6;
            padding: 20px;
        }}
        
        .container {{
            max-width: 1600px;
            margin: 0 auto;
        }}
        
        header {{
            margin-bottom: 32px;
            padding-bottom: 16px;
            border-bottom: 2px solid var(--border);
        }}
        
        h1 {{
            font-size: 2rem;
            margin-bottom: 8px;
        }}
        
        .timestamp {{
            color: var(--text-secondary);
            font-size: 0.875rem;
        }}
        
        .stats {{
            display: grid;
            grid-template-columns: repeat(auto-fit, minmax(200px, 1fr));
            gap: 16px;
            margin-bottom: 24px;
        }}
        
        .stat-card {{
            background: var(--bg-secondary);
            padding: 16px;
            border-radius: 8px;
            border: 1px solid var(--border);
        }}
        
        .stat-card h3 {{
            font-size: 0.875rem;
            color: var(--text-secondary);
            margin-bottom: 8px;
            text-transform: uppercase;
            letter-spacing: 0.05em;
        }}
        
        .stat-card .value {{
            font-size: 1.75rem;
            font-weight: 600;
        }}
        
        .table-container {{
            background: var(--bg-secondary);
            border-radius: 8px;
            border: 1px solid var(--border);
            overflow-x: auto;
            margin-bottom: 24px;
        }}
        
        table {{
            width: 100%;
            border-collapse: collapse;
            min-width: 1200px;
        }}
        
        th {{
            background: var(--bg-card);
            padding: 12px;
            text-align: left;
            font-weight: 600;
            color: var(--text-secondary);
            text-transform: uppercase;
            letter-spacing: 0.05em;
            font-size: 0.75rem;
            cursor: pointer;
            user-select: none;
            position: sticky;
            top: 0;
            z-index: 10;
            white-space: nowrap;
        }}
        
        th:hover {{
            background: var(--bg-primary);
        }}
        
        th.sortable::after {{
            content: " ⇅";
            opacity: 0.3;
        }}
        
        th.sort-asc::after {{
            content: " ↑";
            opacity: 1;
        }}
        
        th.sort-desc::after {{
            content: " ↓";
            opacity: 1;
        }}
        
        td {{
            padding: 12px;
            border-top: 1px solid var(--border);
        }}
        
        tr:hover {{
            background: var(--bg-card);
        }}
        
        .status {{
            font-size: 1.25rem;
        }}
        
        .ticker {{
            font-weight: 600;
            color: var(--accent-blue);
            font-family: 'Courier New', monospace;
        }}
        
        .score {{
            display: inline-block;
            padding: 4px 8px;
            border-radius: 4px;
            font-weight: 600;
        }}
        
        .score.high {{ 
            background: rgba(34, 197, 94, 0.2); 
            color: var(--accent-green); 
        }}
        .score.mid {{ 
            background: rgba(59, 130, 246, 0.2); 
            color: var(--accent-blue); 
        }}
        .score.low {{ 
            background: rgba(239, 68, 68, 0.2); 
            color: var(--accent-red); 
        }}
        
        .good {{ color: var(--accent-green); font-weight: 600; }}
        .bad {{ color: var(--accent-red); font-weight: 600; }}
        
        .failures {{
            margin-top: 24px;
            background: var(--bg-secondary);
            padding: 16px;
            border-radius: 8px;
            border-left: 4px solid var(--accent-red);
        }}
        
        .failures h3 {{
            color: var(--accent-red);
            margin-bottom: 12px;
        }}
        
        .failures ul {{
            list-style: none;
            color: var(--text-secondary);
        }}
        
        .failures li {{
            padding: 4px 0;
            font-family: monospace;
            font-size: 0.875rem;
        }}
        
        @media (max-width: 768px) {{
            .container {{
                padding: 12px;
            }}
            
            th, td {{
                padding: 8px;
                font-size: 0.875rem;
            }}
            
            .stats {{
                grid-template-columns: repeat(2, 1fr);
            }}
        }}
    </style>
</head>
<body>
    <div class="container">
        <header>
            <h1>📊 株価分析ダッシュボード</h1>
            <div class="timestamp">生成日時: {ts_display}</div>
        </header>
        
        <div class="stats">
            <div class="stat-card">
                <h3>分析銘柄数</h3>
                <div class="value">{len(summary_rows)}</div>
            </div>
            <div class="stat-card">
                <h3>🟢 買いシグナル</h3>
                <div class="value" style="color: var(--accent-green);">{buy_signals}</div>
            </div>
            <div class="stat-card">
                <h3>🔴 売りシグナル</h3>
                <div class="value" style="color: var(--accent-red);">{sell_signals}</div>
            </div>
            <div class="stat-card">
                <h3>🟡 様子見</h3>
                <div class="value" style="color: var(--accent-yellow);">{watch_signals}</div>
            </div>
        </div>
        
        <div class="table-container">
            <table id="resultsTable">
                <thead>
                    <tr>
                        <th class="sortable" data-sort="status">状態</th>
                        <th class="sortable" data-sort="ticker">銘柄</th>
                        <th class="sortable" data-sort="name">名前</th>
                        <th class="sortable" data-sort="score">スコア</th>
                        <th class="sortable" data-sort="pf">PF</th>
                        <th class="sortable" data-sort="winrate">勝率</th>
                        <th class="sortable" data-sort="pnl">総損益</th>
                        <th class="sortable" data-sort="trades">回数</th>
                        <th class="sortable" data-sort="price">株価</th>
                        <th class="sortable" data-sort="rsi">RSI</th>
                        <th>理由</th>
                    </tr>
                </thead>
                <tbody>
                    {rows_html}
                </tbody>
            </table>
        </div>
        
        {failures_html}
    </div>
    
    <script>
        // テーブルソート機能
        const table = document.getElementById('resultsTable');
        const headers = table.querySelectorAll('th.sortable');
        let currentSort = {{ column: 'score', order: 'desc' }};
        
        headers.forEach(header => {{
            header.addEventListener('click', () => {{
                const column = header.dataset.sort;
                const order = (currentSort.column === column && currentSort.order === 'desc') ? 'asc' : 'desc';
                
                sortTable(column, order);
                
                // ソート状態の表示を更新
                headers.forEach(h => {{
                    h.classList.remove('sort-asc', 'sort-desc');
                }});
                header.classList.add(order === 'asc' ? 'sort-asc' : 'sort-desc');
                
                currentSort = {{ column, order }};
            }});
        }});
        
        function sortTable(column, order) {{
            const tbody = table.querySelector('tbody');
            const rows = Array.from(tbody.querySelectorAll('tr'));
            
            rows.sort((a, b) => {{
                let aVal, bVal;
                
                switch(column) {{
                    case 'status':
                        aVal = a.cells[0].textContent.trim();
                        bVal = b.cells[0].textContent.trim();
                        const statusOrder = {{ '🟢': 3, '🟡': 2, '🔴': 1 }};
                        aVal = statusOrder[aVal] || 0;
                        bVal = statusOrder[bVal] || 0;
                        break;
                    case 'ticker':
                        aVal = a.cells[1].textContent.trim();
                        bVal = b.cells[1].textContent.trim();
                        return order === 'asc' ? aVal.localeCompare(bVal) : bVal.localeCompare(aVal);
                    case 'name':
                        aVal = a.cells[2].textContent.trim();
                        bVal = b.cells[2].textContent.trim();
                        return order === 'asc' ? aVal.localeCompare(bVal) : bVal.localeCompare(aVal);
                    case 'score':
                        aVal = parseFloat(a.cells[3].textContent);
                        bVal = parseFloat(b.cells[3].textContent);
                        break;
                    case 'pf':
                        let aPF = a.cells[4].textContent.trim();
                        let bPF = b.cells[4].textContent.trim();
                        aVal = aPF === '∞' ? 999999 : parseFloat(aPF) || 0;
                        bVal = bPF === '∞' ? 999999 : parseFloat(bPF) || 0;
                        break;
                    case 'winrate':
                        aVal = parseFloat(a.cells[5].textContent);
                        bVal = parseFloat(b.cells[5].textContent);
                        break;
                    case 'pnl':
                        aVal = parseFloat(a.cells[6].textContent);
                        bVal = parseFloat(b.cells[6].textContent);
                        break;
                    case 'trades':
                        aVal = parseInt(a.cells[7].textContent);
                        bVal = parseInt(b.cells[7].textContent);
                        break;
                    case 'price':
                        aVal = parseFloat(a.cells[8].textContent);
                        bVal = parseFloat(b.cells[8].textContent);
                        break;
                    case 'rsi':
                        aVal = parseFloat(a.cells[9].textContent);
                        bVal = parseFloat(b.cells[9].textContent);
                        break;
                    default:
                        return 0;
                }}
                
                if (order === 'asc') {{
                    return aVal - bVal;
                }} else {{
                    return bVal - aVal;
                }}
            }});
            
            // テーブルを再構築
            rows.forEach(row => tbody.appendChild(row));
        }}
        
        // 初期状態でスコア降順のマークを表示
        const scoreHeader = Array.from(headers).find(h => h.dataset.sort === 'score');
        if (scoreHeader) {{
            scoreHeader.classList.add('sort-desc');
        }}
    </script>
</body>
</html>
    """
    
    path.write_text(html, encoding="utf-8")
    return path


# ==============================
# パイプライン
# ==============================
def write_last_success(excel_path: Path, tickers: List[str], params: Dict[str, float], timeframe: str, interval: str) -> None:
    ts = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    lines = [
        f"time: {ts}",
        f"excel: {excel_path}",
        f"tickers: {', '.join(tickers)}",
        f"timeframe: {timeframe}",
        f"interval: {interval}",
        f"params: {params}",
    ]
    LAST_SUCCESS_FILE.write_text("\n".join(lines) + "\n", encoding="utf-8")


def run_pipeline(control_path: Path):
    """Main pipeline run."""
    tickers, params, timeframe, interval, name_map, recommend_map, scan_cfg, ticker_list = load_control(control_path)

    # tickers.txt（貼るだけ銘柄入力）を取り込む：
    #   - SCAN_MODEなら候補プールへ合流（TICKER_LISTの補助）→ その後 tickers を再計算する
    #   - 通常モードなら実行対象へ合流（SETTINGS☑の補助）
    txt_tickers = load_tickers_from_txt(TICKERS_TXT) if bool(scan_cfg.get("AUTO_IMPORT_TICKERS_TXT", True)) else []
    if bool(scan_cfg.get("AUTO_IMPORT_TICKERS_TXT", True)):
        # どこから読んだか分からないと不安になるので、探索候補も含めてログに出す
        searched = [
            str(TICKERS_TXT),
            str(SCRIPT_DIR / "Tickers.txt"),
            str(Path.cwd() / "tickers.txt"),
            str(Path.cwd() / "Tickers.txt"),
        ]
        if txt_tickers:
            logging.info(f"[PIPE] tickers.txt -> {len(txt_tickers)} tickers (example: {txt_tickers[:5]})")
        else:
            logging.info(f"[PIPE] tickers.txt -> 0 (not found or empty). searched={searched}")

    if txt_tickers:
        if bool(scan_cfg.get("SCAN_MODE", False)):
            ticker_list = _merge_unique(ticker_list, txt_tickers)
            # ★重要: SCAN_MODEの実行対象は ticker_list から決まるので、ここで再計算する
            scan_max = int(scan_cfg.get("SCAN_MAX_TICKERS", 300) or 300)
            tickers = ticker_list[:scan_max]
            logging.info(f"[PIPE] SCAN_MODE: merged tickers.txt into TICKER_LIST pool -> tickers={len(tickers)}")
        else:
            tickers = _merge_unique(tickers, txt_tickers)
            logging.info(f"[PIPE] NORMAL_MODE: merged tickers.txt into enabled tickers -> tickers={len(tickers)}")

    logging.info("[PIPE] start")
    logging.info(f"[PIPE] control={control_path}")
    logging.info(f"[PIPE] tickers={tickers}")
    logging.info(f"[PIPE] timeframe={timeframe} interval={interval}")
    logging.info(f"[PIPE] scan_cfg={scan_cfg}")

    # 取得＆指標（失敗しても全体は止めない）
    all_data: Dict[str, pd.DataFrame] = {}
    failures: List[Dict[str, str]] = []

    for t in tickers:
        try:
            df = fetch_stock_data(t, timeframe, interval)
            df = add_indicators(df, params)
            all_data[t] = df
            logging.info(f"[OK] {t} rows={len(df)}")
        except Exception as e:
            # スキップ（落とさない）
            err = f"{type(e).__name__}: {e}"
            failures.append({"ticker": str(t), "stage": "fetch/indicators", "error": err})
            logging.warning(f"[SKIP] {t} -> {err}")
            logging.debug(traceback.format_exc())
            continue

    out = write_excel_with_charts(all_data, params, name_map, recommend_map, control_path, scan_cfg)
    
    # HTML出力も追加
    html_out = None
    try:
        html_out = write_html_report(all_data, params, name_map, recommend_map, scan_cfg, failures)
        logging.info(f"[HTML] Generated: {html_out}")
    except Exception as e:
        logging.warning(f"[HTML] Failed to generate HTML report: {e}")

    # 失敗銘柄一覧シート（任意、出力が開かれていたらスキップ）
    append_failures_sheet(out, failures)

    # 出力フォルダの掃除（最新N件を残す）
    keep_n = int(scan_cfg.get("OUTPUT_KEEP_LATEST_N", 3) or 3)
    _deleted = cleanup_old_outputs(output_dir=Path(out).parent, pattern="stock_charts_*.xlsx", keep_latest_n=keep_n)

    success_count = len(all_data)
    fail_count = len(failures)

    logging.info(f"[DONE] Output: {out} success={success_count} skipped={fail_count} deleted_old={_deleted} keep_latest_n={keep_n}")

    # A) console + C) popup completion notice
    notify_completion(out, success_count, fail_count)

    # Excel自動オープン
    if bool(scan_cfg.get("AUTO_OPEN_OUTPUT", True)):
        open_file_with_default_app(Path(out))
    
    # HTML自動オープン（Excelの直後）
    if html_out and bool(scan_cfg.get("AUTO_OPEN_OUTPUT", True)):
        logging.info(f"[HTML] Opening dashboard in browser...")
        open_file_with_default_app(Path(html_out))

    return out

def _ticker_sheet_has_name_column(control_path: Path) -> bool:
    """
    TICKER_LIST/SETTINGS のヘッダを見て Name 列があるかを判定（レイアウト差分に強い）
    """
    try:
        sn = _get_ticker_sheet_name(control_path)
        df = pd.read_excel(control_path, sheet_name=sn, engine="openpyxl", nrows=5)
        cols = [str(c).strip() for c in df.columns]
        return "Name" in cols
    except Exception:
        return False



def main():
    run_log, err_log = setup_logging()

    try:
        if not CONTROL_FILE.exists():
            create_control_workbook(CONTROL_FILE)
            print("\n✅ control.xlsx を作成しました。")
            print("   TICKER_LIST / SETTING を確認して、もう一度実行してください。")
            return

        # control.xlsx が古い形式なら自動アップグレード（TICKER_LIST が無い、または SETTINGS に Name 列が無い）
        upgrade_needed = False
        try:
            xl = pd.ExcelFile(CONTROL_FILE, engine="openpyxl")
            # 旧形式も許容：最低限、銘柄シートと設定シートが読めればOK（無理に作り直さない）
            if ("TICKER_LIST" not in xl.sheet_names and "SETTINGS" not in xl.sheet_names) or ("SETTING" not in xl.sheet_names and "GLOBAL" not in xl.sheet_names):
                upgrade_needed = True
        except Exception:
            upgrade_needed = True

        if upgrade_needed:
            logging.info("[CONTROL] upgrade: better UX + text Ticker + Name column")
            existing = _load_existing_control_values(CONTROL_FILE)
            _backup_control(CONTROL_FILE)
            create_control_workbook(CONTROL_FILE, existing=existing)
            print("\n✅ control.xlsx を最新UIにアップグレードしました（バックアップ保存済み）")
            print("   そのままもう一度実行してください。")
            return

        run_pipeline(CONTROL_FILE)

    except Exception:
        err_text = traceback.format_exc()
        with open(err_log, "w", encoding="utf-8") as f:
            f.write(err_text)

        logging.error("Unhandled exception occurred. Wrote detailed traceback to error log.")
        print("\n❌ エラーが発生しました。")
        print(f"   詳細: {err_log}")
        print(f"   進捗: {run_log}")
        raise


if __name__ == "__main__":
    main()
