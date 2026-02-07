# 株価分析ツール v2.0 - 設計ドキュメント

## 📐 アーキテクチャ

### 設計哲学

**Single Source of Truth**: 仕様書が唯一の正
**Fail-Safe**: エラーで止めない
**Extensible**: 後から拡張可能
**Robust**: 構造変化に強い

---

## 🏗️ コンポーネント構造

```
┌─────────────────────────────────────────┐
│           stock_chartstart.py           │
├─────────────────────────────────────────┤
│                                         │
│  ┌─────────────────────────────────┐   │
│  │   Phase 1: control.xlsx 読込    │   │
│  │  - setup_logging()              │   │
│  │  - load_control()               │   │
│  │  - normalize_ticker_df()        │   │
│  │  - normalize_setting_df()       │   │
│  └─────────────────────────────────┘   │
│               ↓                         │
│  ┌─────────────────────────────────┐   │
│  │   Phase 2: Universe構築         │   │
│  │  - build_universe()             │   │
│  │  - fetch_stock_data()           │   │
│  │  - add_indicators()             │   │
│  └─────────────────────────────────┘   │
│               ↓                         │
│  ┌─────────────────────────────────┐   │
│  │   Phase 3: 分析＋出力            │   │
│  │  - calculate_score()            │   │
│  │  - write_excel_output()         │   │
│  └─────────────────────────────────┘   │
│                                         │
└─────────────────────────────────────────┘
```

---

## 🔧 主要コンポーネント

### 1. 正規化層（Normalization Layer）

#### 目的
control.xlsx の構造変化を吸収し、一貫したインターフェースを提供

#### 主要関数

**`normalize_ticker_df(df: pd.DataFrame) -> pd.DataFrame`**

```python
機能:
- 複数の列名候補から Ticker 列を検出
- 最左列をフォールバックとして使用
- ヘッダー行・説明行を自動除外
- 空行・無効値を削除

入力: 任意構造の DataFrame
出力: df["Ticker"] を必ず持つ DataFrame

対応列名:
- Ticker, ticker, TICKER
- Symbol, symbol, SYMBOL
- Code, code, CODE
- 銘柄, 銘柄コード, ティッカー, シンボル
```

**`normalize_setting_df(df: pd.DataFrame) -> Dict[str, Any]`**

```python
機能:
- Key-Value 構造を検出
- ヘッダー行・コメント行を自動除外
- 辞書形式に変換

入力: SETTING シートの DataFrame
出力: {Key: Value} 辞書

対応列名:
- Key: Key, key, KEY, 設定, パラメータ
- Value: Value, value, VALUE, 設定値, 値
```

#### 拡張ポイント

新しい列名パターンを追加:
```python
ticker_candidates = [
    "Ticker", "ticker", "TICKER",
    # 新規追加
    "StockCode", "stock_code", "証券コード"
]
```

---

### 2. 設定取得層（Configuration Layer）

#### 型安全な設定取得

**`get_setting_str(settings, key, default="")`**
- 文字列として取得
- None/NaN を default に変換

**`get_setting_int(settings, key, default=0)`**
- 整数として取得
- パース失敗時は default

**`get_setting_bool(settings, key, default=False)`**
- 真偽値として取得
- ON/OFF, ☑/☐ に対応

#### 使用例

```python
settings, ticker_df = load_control(CONTROL_FILE)

# 文字列
timeframe = get_setting_str(settings, "TIMEFRAME", "6mo")
# -> "6mo" or "1y" or default

# 整数
max_tickers = get_setting_int(settings, "SCAN_MAX_TICKERS", 100)
# -> 100 or 200 or default

# 真偽値
scan_mode = get_setting_bool(settings, "SCAN_MODE", False)
# -> ON→True, OFF→False, 不明→default
```

---

### 3. Universe構築層（Universe Layer）

#### 目的
銘柄リストの決定ロジックを抽象化

#### 現在の実装

```python
def build_universe(settings, ticker_df) -> List[str]:
    """
    UNIVERSE_MODE に基づいて銘柄リストを構築
    
    MANUAL: TICKER_LIST から直接
    MARKET: 市場全体（未実装）
    ACTIVE: 出来高上位（未実装）
    """
```

#### 拡張方法

**MARKET モードの実装例**:
```python
elif universe_mode == "MARKET":
    country = get_setting_str(settings, "COUNTRY", "US")
    exchange = get_setting_str(settings, "EXCHANGE", "ALL")
    
    if country == "US":
        tickers = fetch_us_market_tickers(exchange)
    elif country == "JP":
        tickers = fetch_jp_market_tickers(exchange)
    
    return tickers[:scan_max_tickers]
```

**ACTIVE モードの実装例**:
```python
elif universe_mode == "ACTIVE":
    # 出来高上位を取得
    tickers = fetch_active_tickers(
        country=get_setting_str(settings, "COUNTRY"),
        top_n=scan_max_tickers
    )
    return tickers
```

---

### 4. データ取得層（Data Layer）

#### デュアルモード設計

```python
USE_YFINANCE = False  # グローバルフラグ

def fetch_stock_data(ticker, timeframe, interval):
    if USE_YFINANCE:
        # 本番: yfinance で取得
        df = yf.download(...)
    else:
        # 開発: モックデータ生成
        df = generate_mock_data(ticker, days)
    
    return df
```

#### 利点
- ネットワーク不要でテスト可能
- 本番/開発の切り替えが簡単
- エラー処理の統一

---

### 5. 指標計算層（Indicator Layer）

#### 現在の実装

```python
def add_indicators(df: pd.DataFrame) -> pd.DataFrame:
    """
    テクニカル指標を追加
    
    実装済み:
    - MA (移動平均)
    - RSI (相対力指数)
    - MACD (移動平均収束拡散)
    - Bollinger Bands (ボリンジャーバンド)
    """
```

#### 拡張方法

**新しい指標の追加**:
```python
def add_indicators(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    
    # 既存指標
    # ... MA, RSI, MACD, BB ...
    
    # 新規追加: ATR (Average True Range)
    high_low = df["High"] - df["Low"]
    high_close = abs(df["High"] - df["Close"].shift())
    low_close = abs(df["Low"] - df["Close"].shift())
    
    true_range = pd.concat([high_low, high_close, low_close], axis=1).max(axis=1)
    df["ATR"] = true_range.rolling(window=14).mean()
    
    # 新規追加: Stochastic Oscillator
    low_14 = df["Low"].rolling(window=14).min()
    high_14 = df["High"].rolling(window=14).max()
    df["Stoch_K"] = 100 * (df["Close"] - low_14) / (high_14 - low_14)
    df["Stoch_D"] = df["Stoch_K"].rolling(window=3).mean()
    
    return df
```

---

### 6. スコアリング層（Scoring Layer）

#### 現在の実装

```python
def calculate_score(df: pd.DataFrame) -> float:
    """
    スコア計算（0-100）
    
    評価項目:
    - RSI (20点)
    - MACD (30点)
    - トレンド (50点)
    """
```

#### 拡張方法

**重み付けのカスタマイズ**:
```python
def calculate_score(df: pd.DataFrame, weights: Dict[str, float]) -> float:
    """
    weights = {
        "rsi": 0.2,
        "macd": 0.3,
        "trend": 0.5
    }
    """
    latest = df.iloc[-1]
    score = 0.0
    
    # RSI
    rsi = latest.get("RSI", 50)
    if 30 <= rsi <= 70:
        score += 100 * weights.get("rsi", 0.2)
    
    # MACD
    macd = latest.get("MACD", 0)
    signal = latest.get("MACD_SIGNAL", 0)
    if macd > signal:
        score += 100 * weights.get("macd", 0.3)
    
    # トレンド
    ma5 = latest.get("MA5", 0)
    ma25 = latest.get("MA25", 0)
    if ma5 > ma25:
        score += 100 * weights.get("trend", 0.5)
    
    return score
```

---

## 🚀 拡張ガイド

### 新しい機能の追加

#### 1. 新しい UNIVERSE_MODE の実装

**ステップ**:
1. `build_universe()` に新しいモードを追加
2. 必要な設定を `control.xlsx` に追加
3. テスト用の銘柄リストを準備

**例: SECTOR モード**:
```python
def build_universe(settings, ticker_df) -> List[str]:
    universe_mode = get_setting_str(settings, "UNIVERSE_MODE", "MANUAL").upper()
    
    # 新規追加
    if universe_mode == "SECTOR":
        sector = get_setting_str(settings, "SECTOR", "TECH")
        tickers = fetch_sector_tickers(sector)
        return tickers[:get_setting_int(settings, "SCAN_MAX_TICKERS", 100)]
    
    # 既存モード
    elif universe_mode == "MANUAL":
        # ...
```

#### 2. 新しい出力フォーマット

**ステップ**:
1. 新しい書き込み関数を作成
2. `run_pipeline()` から呼び出し

**例: JSON 出力**:
```python
def write_json_output(all_data: Dict[str, pd.DataFrame], settings: Dict) -> Path:
    """JSON形式で出力"""
    output_path = OUTPUT_DIR / f"analysis_{timestamp}.json"
    
    result = {
        "timestamp": datetime.now().isoformat(),
        "settings": settings,
        "data": {}
    }
    
    for ticker, df in all_data.items():
        result["data"][ticker] = {
            "score": calculate_score(df),
            "latest": df.iloc[-1].to_dict()
        }
    
    with open(output_path, "w") as f:
        json.dump(result, f, indent=2, ensure_ascii=False)
    
    return output_path
```

#### 3. キャッシュ機能の実装

**ステップ**:
1. キャッシュ読み書き関数を作成
2. `fetch_stock_data()` に組み込み

**例**:
```python
def fetch_stock_data_with_cache(ticker, timeframe, interval):
    cache_key = f"{ticker}_{timeframe}_{interval}"
    cache_path = CACHE_DIR / f"{cache_key}.parquet"
    
    # キャッシュ確認
    if cache_path.exists():
        cache_age = time.time() - cache_path.stat().st_mtime
        ttl = get_setting_int(settings, "CACHE_TTL_HOURS", 24) * 3600
        
        if cache_age < ttl:
            logging.debug(f"[CACHE] HIT: {ticker}")
            return pd.read_parquet(cache_path)
    
    # データ取得
    df = fetch_stock_data(ticker, timeframe, interval)
    
    # キャッシュ保存
    df.to_parquet(cache_path)
    logging.debug(f"[CACHE] SAVE: {ticker}")
    
    return df
```

---

## 🐛 デバッグガイド

### ログレベルの調整

```python
# 詳細ログを有効化
logger.setLevel(logging.DEBUG)

# ファイルハンドラのみ詳細、コンソールは INFO
fh.setLevel(logging.DEBUG)
ch.setLevel(logging.INFO)
```

### 一般的な問題と解決法

#### 問題: 列名が認識されない

**原因**: 新しい列名パターン  
**解決**: `normalize_ticker_df()` の候補リストに追加

```python
ticker_candidates = [
    "Ticker", "ticker", "TICKER",
    # ここに追加
    "YourNewColumnName"
]
```

#### 問題: データ取得失敗

**原因**: yfinance のエラー、ネットワーク問題  
**解決**: ログを確認し、必要に応じてリトライロジック追加

```python
def fetch_stock_data_with_retry(ticker, timeframe, interval, max_retries=3):
    for i in range(max_retries):
        try:
            return fetch_stock_data(ticker, timeframe, interval)
        except Exception as e:
            if i == max_retries - 1:
                raise
            logging.warning(f"[RETRY] {ticker} - attempt {i+1}/{max_retries}")
            time.sleep(2 ** i)  # Exponential backoff
```

---

## 📊 パフォーマンス最適化

### 1. 並列処理

```python
from concurrent.futures import ThreadPoolExecutor, as_completed

def run_pipeline_parallel(control_path: Path):
    settings, ticker_df = load_control(control_path)
    tickers = build_universe(settings, ticker_df)
    
    all_data = {}
    failures = []
    
    with ThreadPoolExecutor(max_workers=5) as executor:
        future_to_ticker = {
            executor.submit(fetch_and_process, ticker, timeframe, interval): ticker
            for ticker in tickers
        }
        
        for future in as_completed(future_to_ticker):
            ticker = future_to_ticker[future]
            try:
                df = future.result()
                all_data[ticker] = df
            except Exception as e:
                failures.append({"ticker": ticker, "error": str(e)})
```

### 2. メモリ最適化

```python
# 大量銘柄処理時はバッチ処理
BATCH_SIZE = 50

for i in range(0, len(tickers), BATCH_SIZE):
    batch = tickers[i:i+BATCH_SIZE]
    batch_data = process_batch(batch)
    write_batch_to_disk(batch_data)
    # メモリ解放
    del batch_data
```

---

## ✅ テストガイド

### 単体テスト例

```python
def test_normalize_ticker_df():
    # テストデータ
    df = pd.DataFrame({
        "Symbol": ["AAPL", "MSFT", "NaN"],
        "Name": ["Apple", "Microsoft", "Invalid"]
    })
    
    # 実行
    result = normalize_ticker_df(df)
    
    # 検証
    assert "Ticker" in result.columns
    assert len(result) == 2  # NaN は除外
    assert result["Ticker"].tolist() == ["AAPL", "MSFT"]

def test_get_setting_bool():
    settings = {"SCAN_MODE": "ON", "AUTO_OPEN": "OFF"}
    
    assert get_setting_bool(settings, "SCAN_MODE") == True
    assert get_setting_bool(settings, "AUTO_OPEN") == False
    assert get_setting_bool(settings, "UNKNOWN", True) == True
```

---

## 📚 参考資料

### 仕様書との対応

| 仕様書要求 | 実装箇所 |
|---------|--------|
| 相対パス厳守 | `SCRIPT_DIR = Path(__file__).resolve().parent` |
| 正規化関数の共通化 | `normalize_ticker_df()`, `normalize_setting_df()` |
| エラーで止めない | `try-except` + `failures` リスト |
| 列名のハードコード回避 | 候補リスト + フォールバック |

### コーディング規約

- 関数名: `snake_case`
- クラス名: `PascalCase`（現在未使用）
- 定数: `UPPER_CASE`
- 型ヒント: 必須（`-> Type` 形式）
- ドキュメント: Docstring必須

---

**v2.0** - 2026-02-02  
設計ドキュメント
