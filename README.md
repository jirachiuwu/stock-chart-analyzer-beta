# 株価分析ツール v3.1 - UNIVERSE対応版

## 新機能：UNIVERSE_MODE

銘柄リストの取得方法を3つから選択できます。

### 1. MANUAL（手動）
- `control.xlsx`の`TICKER_LIST`シートで☑した銘柄のみ分析
- 少数銘柄を継続監視する場合に最適

### 2. MARKET（市場全体）
- 指定した市場の全銘柄を自動取得
- **米国**: NASDAQ / NYSE / AMEX / ALL
- **日本**: PRIME（将来的にSTD/GRW対応予定）
- キャッシュ機能で高速化（デフォルト7日間有効）

### 3. ACTIVE（今日動いている銘柄）
- 出来高などの指標で上位N銘柄を抽出
- トレンドに乗った銘柄を自動発見
- キャッシュ機能（デフォルト3時間有効）

## 使い方

### 基本的な実行
```bash
# 実際のデータで実行（yfinance必要）
python stock_chartstart.py

# モックデータでテスト
python stock_chartstart.py --mock
```

### control.xlsxの設定

**SETTINGシート**で以下を設定：

| Key | 説明 | 例 |
|-----|------|-----|
| **UNIVERSE_MODE** | 銘柄リスト取得方法 | MANUAL / MARKET / ACTIVE |
| **COUNTRY** | 国・市場 | US / JP |
| **EXCHANGE** | 取引所 | ALL / NASDAQ / NYSE / AMEX / PRIME |
| **SCAN_MAX_TICKERS** | 最大分析銘柄数 | 3000 |
| **CACHE_DIR** | キャッシュ保存先 | cache（相対パス可） |
| **CACHE_TTL_MARKET_DAYS** | MARKETキャッシュ有効期限（日） | 7 |
| **CACHE_TTL_ACTIVE_HOURS** | ACTIVEキャッシュ有効期限（時間） | 3 |

### 設定例

#### 例1: 米国市場全体をスキャン
```
UNIVERSE_MODE = MARKET
COUNTRY = US
EXCHANGE = ALL
SCAN_MAX_TICKERS = 3000
```
→ NASDAQ/NYSE/AMEX全銘柄から最大3000銘柄を分析

#### 例2: 日本株プライム市場
```
UNIVERSE_MODE = MARKET
COUNTRY = JP
EXCHANGE = PRIME
SCAN_MAX_TICKERS = 500
```

#### 例3: 今日の出来高上位をチェック
```
UNIVERSE_MODE = ACTIVE
COUNTRY = US
ACTIVE_TOPN = 2000
ACTIVE_METRIC = volume
```

#### 例4: 手動で厳選した銘柄のみ
```
UNIVERSE_MODE = MANUAL
```
→ TICKER_LISTの☑だけ分析

## 売買戦略

### エントリー条件（買い）
- RSI < 40（デフォルト。PRESETで変更可能）
- **AND** ゴールデンクロス（MA5がMA25を上抜け）

### イグジット条件（売り）
- RSI > 65（デフォルト）
- **OR** デッドクロス（MA5がMA25を下抜け）

### バックテスト
- 実際のエントリー→イグジットを追跡
- プロフィットファクター（PF）= 総利益 / 総損失
- 勝率、総損益、最大ドローダウンを計算

## HTMLレポート機能

### インタラクティブソート
- **列ヘッダークリック**で昇順/降順ソート
- 状態、銘柄、スコア、PF、勝率など全列対応

### 色分け表示
- 🟢 買いシグナル（条件満たす）
- 🔴 売りシグナル（決済タイミング）
- ⚪ 様子見
- スコア: 緑（高）/ 青（中）/ 赤（低）
- PF: 緑（≥1.0）/ 赤（<1.0）

## キャッシュ管理

### キャッシュの仕組み
- 初回実行時: APIから市場データ取得 → `cache/`に保存
- 2回目以降: キャッシュから読み込み（高速）
- 有効期限切れ: 自動的に再取得

### キャッシュファイル
```
cache/
  ├── market_US_ALL.json        # 米国市場全体
  ├── market_JP_PRIME.json      # 日本プライム市場
  └── active_US_volume.json     # 米国出来高上位
```

### キャッシュクリア
```bash
# 手動で削除
rm -rf cache/

# または有効期限を短く設定
CACHE_TTL_MARKET_DAYS = 1
```

## 依存ライブラリ

```bash
pip install pandas numpy yfinance openpyxl requests beautifulsoup4
```

## トラブルシューティング

### "Failed to resolve 'api.nasdaq.com'"
→ ネットワークアクセスが制限されています
- `--mock`でモックデータを使用
- または`UNIVERSE_MODE=MANUAL`に変更

### "requests/bs4未インストール"
→ ライブラリをインストール
```bash
pip install requests beautifulsoup4
```

### 銘柄データ取得エラーが多い
→ `SCAN_MAX_TICKERS`を減らす
```
SCAN_MAX_TICKERS = 500  # 3000 → 500
```

## ファイル構成

```
stock_chartstart.py      # メインプログラム
control.xlsx             # 設定ファイル
  ├── SETTING            # 全体設定
  ├── PRESET             # RSI/PF閾値プリセット
  ├── TICKER_LIST        # 手動銘柄リスト
  └── DV                 # ドロップダウン値（編集不要）

output/                  # 出力先
  └── stock_report_*.html

logs/                    # ログファイル
  └── stock_*.log

cache/                   # 銘柄リストキャッシュ
  └── *.json
```

## バージョン履歴

### v3.1（最新）
- ✨ UNIVERSE_MODE機能追加
- ✨ MARKET/ACTIVE/MANUAL 3モード対応
- ✨ キャッシュ機構実装
- 🐛 米国市場API取得対応

### v3.0
- ✨ 正確なバックテスト実装
- ✨ インタラクティブソート機能
- ✨ RSI計算精度向上（Wilder's smoothing）
- 🎨 ダークテーマUI

### v2.0
- 初期リリース

## ライセンス

MIT License
