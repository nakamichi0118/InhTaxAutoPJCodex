# SOROBOCR（AI-OCR）+ 相続税計算 システム統合ガイド

資料自動整理アプリとの統合に向けた技術情報。

---

## A1. 技術スタック

| 項目 | AI-OCRアプリ（SOROBOCR） |
|------|--------------------------|
| フロントエンド（メイン） | 静的HTML + vanilla JS（`webapp/index.html`）、Chart.js（CDN） |
| フロントエンド（台帳） | React 18 + Vite + TypeScript（`ledger_frontend/`）、Tailwind CSS、lucide-react |
| バックエンド | Python 3.11 + FastAPI |
| DB | SQLite（WALモード）× 2: `data/ledger.db`（台帳）、`data/analytics.db`（分析） |
| ホスティング | Railway（$5プラン）+ Volume（永続ストレージ） |
| フロントエンドホスティング | Cloudflare Pages（`inhtaxautopjcodex.pages.dev`）+ カスタムドメイン `www.sorobocr.taxlawyer328.jp` |
| パッケージマネージャ | pip（Python）、npm（React部分） |
| 主要依存 | `fastapi`, `uvicorn`, `requests`, `pypdf`, `azure-ai-formrecognizer`, `python-dotenv` |

**相続税計算アプリは現状 Excel VBAマクロ（財産目録.xlsm）で運用中。独立したWebアプリとしては未開発。**

---

## A2. API仕様

- **REST API**（GraphQLではない）
- API仕様書: このドキュメント（OpenAPI/Swagger自動生成は `/docs` で閲覧可能）
- ベースURL: `https://inhtaxautopjcodex-production.up.railway.app`

### 認証方式

| 対象 | 方式 |
|------|------|
| PDF解析API | 認証なし（社内ツール前提） |
| 分析API | クエリパラメータ `?password=xxx`（環境変数 `ANALYTICS_PASSWORD`） |
| 台帳API | 認証なし |

### エンドポイント一覧

```
# ヘルスチェック
GET  /api/ping                          → {"status": "ok"}

# PDF解析（非同期ジョブ）
POST /api/analyze/pdf                   → {"job_id": "xxx"}
GET  /api/jobs/{id}                     → ジョブ状態ポーリング
GET  /api/jobs/{id}/result              → 完了結果（JSON）
GET  /api/jobs/{id}/result?format=csv   → 完了結果（CSV）

# 台帳CRUD
GET    /api/ledger/cases
POST   /api/ledger/cases
GET    /api/ledger/cases/{id}/assets
POST   /api/ledger/cases/{id}/assets
PUT    /api/ledger/assets/{id}
DELETE /api/ledger/assets/{id}

# 不動産（JON API連携）
GET  /api/jon/status                    → JON API接続状態
POST /api/jon/locating                  → 位置特定
POST /api/jon/rosenka                   → 路線価図取得
POST /api/jon/registration              → 登記取得
POST /api/jon/batch                     → バッチ処理
GET  /api/jon/batch/{id}                → バッチ状態

# 分析ダッシュボード
GET  /api/analytics/summary?password=xxx&start_date=...&end_date=...
GET  /api/analytics/daily?password=xxx&...
GET  /api/analytics/endpoints?password=xxx&...
GET  /api/analytics/doc-types?password=xxx&...
GET  /api/analytics/logs?password=xxx&limit=500

# Swagger UI（自動生成）
GET  /docs
```

---

## A3. 相続税計算アプリ固有

### 現状

相続税計算は **Excel VBAマクロ**（`財産目録 ◯◯様.xlsm`）が担当。Web化は未着手。

### 入力データ形式

SOROBOCRが出力するJSON/CSVを VBA がAPIで取得し自動転記。構造化データの形式:

```json
{
  "version": "2.0",
  "accounts": [
    {
      "id": "acct_0001",
      "name": "トクナガ スエコ",
      "number": "420573",
      "category": "bank_deposit",
      "source_document": "佐賀BK取引履歴.pdf"
    }
  ],
  "transactions": [
    {
      "id": "acct_0001-txn-00001",
      "account_id": "acct_0001",
      "transaction_date": "2016-01-18",
      "description": "サガケン ケンケンコウゾウシンカ",
      "withdrawal_amount": null,
      "deposit_amount": 138380,
      "balance": 145520
    }
  ]
}
```

### 外部からデータを渡す受け口

**現在存在する受け口:**

| 財産種類 | 受け口 | 備考 |
|---------|--------|------|
| 預貯金（通帳取引データ） | `POST /api/analyze/pdf` → JSON/CSV出力 | OCR→構造化済み |
| 不動産（土地・家屋） | `POST /api/jon/batch` | JON API連携で登記・路線価自動取得 |
| 有価証券 | なし | 未対応 |
| 生命保険 | なし | 未対応 |
| 債務・葬式費用 | なし | 未対応 |

**資料自動整理アプリから渡したいデータへの対応状況:**

| データ | 対応 | 方法 |
|--------|------|------|
| 土地: 所在地、地目、地積、評価額、路線価 | ✅ | 名寄帳OCR → JON API → 構造化JSON |
| 預貯金: 金融機関名、口座種別、残高、利息 | ✅ | 通帳/取引明細OCR → 構造化JSON |
| 有価証券: 銘柄、数量、評価額 | ❌ | 未対応（開発すれば追加可能） |
| 保険金: 保険会社、契約者、受取人、支払額 | ❌ | 未対応 |
| 債務: 種類、金額 | ❌ | 未対応 |
| 葬式費用: 種類、金額 | ❌ | 未対応 |

---

## A4. AI-OCRアプリ固有

### OCRエンジン

| エンジン | 用途 | 備考 |
|---------|------|------|
| **Gemini 2.5 Pro** | メイン（全書類） | ページ単位並列処理（max_workers=4） |
| Azure Form Recognizer | フォールバック | Gemini失敗時のみ |

### 対応ファイル形式

- **入力**: PDF のみ（画像PDFもOK、Gemini が直接OCR）
- **対応書類種別**: 通帳、取引明細表、取引推移表、名寄帳/固定資産評価証明書

### 出力データ形式

構造化JSON（座標情報なし、テキスト+金額+日付の構造化データ）:

```json
{
  "version": "2.0",
  "accounts": [...],
  "transactions": [
    {
      "transaction_date": "2024-01-18",
      "description": "サガケン ケンケンコウフクシセイサク",
      "withdrawal_amount": null,
      "deposit_amount": 150020,
      "balance": 10774263,
      "correction_note": null
    }
  ]
}
```

CSV出力も可能:
```
取引日,摘要,出金,入金,残高,補正メモ
2024-01-18,サガケン ケンケンコウフクシセイサク,,150020,10774263,
```

### 資料自動整理アプリからの想定利用パターン

```
資料アップロード
    ↓
POST /api/analyze/pdf (file=xxx.pdf)
    ↓
{"job_id": "abc123"}
    ↓
GET /api/jobs/abc123 (ポーリング、3秒間隔推奨)
    ↓
status: "completed"
    ↓
GET /api/jobs/abc123/result
    ↓
構造化JSON（上記フォーマット）
    ↓
AI分類エンジンが資料種類を判別
    ↓
金額・日付・名称を自動整理に利用
```

**注意事項:**
- ジョブは非同期。POSTは即座にjob_idを返し、バックグラウンドで処理
- 4ページPDFで約30-60秒（Gemini応答次第）
- 大容量PDF（20MB超）は自動でGemini Files APIにアップロード
- ジョブ結果はメモリ保持（サーバー再起動で消失）。永続化が必要なら別途DB保存が必要

---

## A5. 統合に向けて

### 推奨アーキテクチャ: マイクロサービス（API連携）

```
┌───────────────────────────────────────────┐
│  資料自動整理アプリ（フロントエンド）       │  Cloudflare Pages
│  - 案件管理UI                              │
│  - DocuWorksライク文書操作                  │
│  - AI分類UI                                │
│  - チェックリスト                           │
└──────────┬──────────┬──────────────────────┘
           │          │
           ▼          ▼
┌──────────────┐  ┌──────────────────┐
│ SOROBOCR     │  │ 資料整理API       │  Cloudflare Workers
│ (Railway)    │  │ (新規開発)        │  or Railway
│              │  │                  │
│ - OCR API    │  │ - ファイル管理    │
│ - JON API    │  │ - AI分類         │
│ - 台帳API    │  │ - アノテーション  │
│ - 分析API    │  │ - チェックリスト  │
└──────────────┘  └──────────────────┘
                          │
                          ▼
                  ┌──────────────────┐
                  │ ストレージ        │
                  │ Cloudflare R2    │
                  │ or GCS           │
                  │ (PDF/画像保存)   │
                  └──────────────────┘
```

### 「資料自動整理アプリをベースにして組み込む」案への見解

**賛成。** ただし注意点:

- SOROBOCR のOCR機能は **APIとして呼び出す形** が最適（コードを直接組み込むのではなく）
- 理由: Gemini API呼び出しは重い処理（30-60秒/PDF）なので、非同期ジョブ+ポーリングの既存パターンをそのまま使える
- フロントエンドは資料自動整理アプリに統一して、SOROBOCR はバックエンドAPIサーバーとして利用するのが良い
- 将来的に相続税計算もWeb化するなら、同じパターンで別APIサービスとして追加

### 共通認証基盤

現状不要（社内限定ツール）。必要になったら:
- **Firebase Auth**: 最も手軽。Googleログインですぐ使える
- **Cloudflare Access**: Cloudflare Pages使うなら相性◎。メール認証で簡単

### 共通UIコンポーネント

- デザイントークン（CSS変数）は `Docs/ANALYTICS_INTEGRATION.md` に定義済み
- 共通コンポーネントライブラリは未整備
- React採用なら shadcn/ui や Radix がおすすめ（SOROBOCR の台帳部分は React 18 + Tailwind）

---

## A6. 現在の進捗

| アプリ | 状況 | 詳細 |
|--------|------|------|
| AI-OCR（SOROBOCR） | **本番稼働中** | 通帳・名寄帳・取引明細表対応。Excel VBA連携で60-70人利用中 |
| 相続税計算 | **Excel VBAで運用中** | Web化は未着手。Excel→Web移行は中長期課題 |
| 資料自動整理 | 要件定義中 | そちらで開発中 |

**スケジュール:** SOROBOCR は継続的に機能追加中。明確なロードマップはなく、ユーザーからのフィードバックドリブンで開発。

---

## 参考ファイル

| ファイル | 内容 |
|---------|------|
| `Docs/ANALYTICS_INTEGRATION.md` | デザイントークン・分析API詳細 |
| `Docs/CSV_SPEC.md` | CSV出力仕様・中間JSON形式 |
| `Docs/USAGE.md` | ユーザーガイド |
| `CLAUDE.md` | 開発ガイド（コマンド・アーキテクチャ・環境変数） |
| `webapp/index.html` | メインフロントエンド |
| `backend/app/main.py` | FastAPIバックエンド |
| `backend/app/gemini.py` | Gemini OCR処理 |
