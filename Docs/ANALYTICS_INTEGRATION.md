# SOROBOCR 分析ダッシュボード統合ガイド

RPAダッシュボードとの統合用の技術情報。

---

## 1. デザイン情報

### CSSフレームワーク
独自CSS（フレームワーク不使用）。CSS変数でデザイントークン管理。

### カラーパレット
```css
:root {
    --bg: #f5f7fb;           /* 背景 */
    --surface: #ffffff;       /* カード背景 */
    --border: #e2e8f0;        /* ボーダー */
    --text: #1f2937;          /* テキスト */
    --muted: #64748b;         /* サブテキスト */
    --accent: #4f6ef7;        /* プライマリ/インディゴ */
    --accent-weak: #e8edff;   /* アクセント薄 */
    --success: #16a34a;       /* 緑 */
    --success-weak: #f0fdf4;
    --warning: #d97706;       /* オレンジ */
    --warning-weak: #fffbeb;
    --danger: #e1524a;        /* 赤 */
    --danger-weak: #fdeeed;
}
```

### フォント
```css
font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, 'Helvetica Neue', Arial, sans-serif;
/* コード部分のみ: */
font-family: 'SF Mono', 'Fira Code', monospace;
```

### カード・テーブルスタイル
```css
/* カード共通 */
border-radius: 6px;
border: 1px solid var(--border);
background: var(--surface);
padding: 16px 20px;            /* stat-card */
padding: 20px;                 /* chart-card, highlight-card */
/* box-shadow なし（border のみ） */

/* ハイライトカード（左ボーダー付き） */
border-left: 3px solid;  /* .cost → var(--warning), .time → var(--success) */

/* テーブル */
border-collapse: collapse;
font-size: 13px;
th: font-size 11px, uppercase, letter-spacing 0.5px, color var(--muted)
td: padding 10px 12px, border-bottom 1px solid var(--border)
tr:hover { background: var(--bg); }
```

### レスポンシブ
```css
.container { max-width: 1200px; margin: 0 auto; padding: 24px; }
.stats-grid { grid-template-columns: repeat(auto-fit, minmax(180px, 1fr)); }
.charts-section { grid-template-columns: 2fr 1fr; }
@media (max-width: 900px) { .charts-section { grid-template-columns: 1fr; } }
@media (max-width: 700px) { .charts-row { grid-template-columns: 1fr; } }
```

---

## 2. アプリの概要と指標

### 概要
相続税申告に必要な通帳・名寄帳等の金融書類をPDFアップロードし、Gemini AI OCRで読み取ってCSV/JSON出力する業務自動化ツール（SOROBOCR）。

### 削減時間の計算方法
```
削減時間(分) = 処理ページ数 × 5分/ページ + 不動産バッチ件数 × 15分/件
```
- ページ数はジョブ完了時にDBに記録（`/internal/job-completed` イベントの `extra.pages`）
- ページ数データがない過去分は `PDF件数 × 5ページ` でフォールバック

### ダッシュボード表示指標

| タブ | 指標 |
|------|------|
| 概要 | 実利用回数（セッション推定）、ユーザー数（ユニークIP）、PDF解析完了数、総APIコール数 |
| 概要 | 日別アクセス数チャート、クライアント種別ドーナツ、機能別利用チャート、書類種別ドーナツ |
| ログ | アクセスログテーブル（日時、エンドポイント、メソッド、クライアント、書類種、ステータス、応答時間） |
| コスト | 概算API利用料金(¥)、削減時間(時間/分)、PDF解析回数、ページ数、Excel/Web内訳、JON API数、料金内訳テーブル |

---

## 3. 技術スタック

- **フロントエンド**: 静的HTML + vanilla JS（`webapp/analytics.html`、フレームワーク不使用）。Chart.js (CDN) でグラフ描画
- **バックエンド**: Python 3.11 + FastAPI。`backend/app/analytics/` にルーター・ストア・ミドルウェア
- **DB**: SQLite（`data/analytics.db`）WALモード
- **ホスティング**: Railway（$5プラン）+ Volume（永続ストレージ）

---

## 4. API情報

### ベースURL
```
https://inhtaxautopjcodex-production.up.railway.app
```

### 認証
クエリパラメータ `password` で認証（`?password=xxx`）。環境変数 `ANALYTICS_PASSWORD` で設定。

### エンドポイント一覧

| Method | Path | 説明 |
|--------|------|------|
| GET | `/api/analytics/summary?password=xxx&start_date=2025-02-01&end_date=2026-02-10` | 集計サマリー |
| GET | `/api/analytics/daily?password=xxx&start_date=...&end_date=...` | 日別統計 |
| GET | `/api/analytics/endpoints?password=xxx&...` | エンドポイント別統計 |
| GET | `/api/analytics/doc-types?password=xxx&...` | 書類種別統計 |
| GET | `/api/analytics/logs?password=xxx&limit=500` | アクセスログ |

### `/api/analytics/summary` レスポンスJSON
```json
{
  "client_counts": { "web": 42, "excel": 199, "script": 3 },
  "total_requests": 244,
  "unique_endpoints": 15,
  "avg_duration_ms": 1523.45,
  "unique_users": { "web": 2, "excel": 8 },
  "sessions": { "web": 12, "excel": 45 },
  "completed_analyses": 30,
  "completed_by_client": { "web": 5, "excel": 25 },
  "pdf_analysis_count": 30,
  "total_pages_processed": 150,
  "jon_batch_count": 5,
  "jon_single_count": 12,
  "estimated_cost_yen": 534,
  "saved_minutes": 825,
  "excel_analysis_count": 25,
  "web_analysis_count": 5
}
```

### `/api/analytics/daily` レスポンス
```json
[
  { "date": "2026-02-01", "client_type": "excel", "count": 15 },
  { "date": "2026-02-01", "client_type": "web", "count": 3 }
]
```

---

## 5. 共通CSSデザイントークン

### CSS変数（コピペ可能）
```css
:root {
    --bg: #f5f7fb;
    --surface: #ffffff;
    --border: #e2e8f0;
    --text: #1f2937;
    --muted: #64748b;
    --accent: #4f6ef7;
    --accent-weak: #e8edff;
    --success: #16a34a;
    --success-weak: #f0fdf4;
    --warning: #d97706;
    --warning-weak: #fffbeb;
    --danger: #e1524a;
    --danger-weak: #fdeeed;
}

* { box-sizing: border-box; margin: 0; padding: 0; }

body {
    font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, 'Helvetica Neue', Arial, sans-serif;
    background: var(--bg);
    color: var(--text);
    line-height: 1.6;
}
```

### Chart.js カラー定数
```js
const GRID_COLOR = 'rgba(0,0,0,0.04)';
const TICK_COLOR = '#94a3b8';
const ACCENT = '#4f6ef7';
const ACCENT_LIGHT = 'rgba(79,110,247,0.15)';
const DOUGHNUT_COLORS = ['#4f6ef7','#22c55e','#f59e0b','#e1524a','#8b5cf6','#14b8a6','#ec4899'];
```

### ファイル配置
- 分析HTML: `webapp/analytics.html`（単一ファイル、CSS+JS インライン）
- バックエンドAPI: `backend/app/analytics/router.py`
- データストア: `backend/app/analytics/store.py`
- ミドルウェア: `backend/app/analytics/middleware.py`
