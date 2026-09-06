# InhTaxAutoPJCodex 作業ガイド

## 目的

相続税申告向けの通帳PDF解析と仕訳CSV生成を行う。`webapp/` のフロントエンドから `backend/` のAPIを呼び、Gemini解析結果をCSVとして返す構成。

## 構成

- `.github/`
- `.venv/`
- `backend/`
- `Docs/`
- `examples/`
- `image/`
- `ledger_frontend/`
- `Logs/`
- `scripts/`
- `src/`
- `test/`
- `tests/`

## 実在する検証コマンド

```powershell
python -m pytest
```

記載のないテスト・lint・ビルドコマンドを推測で作らない。既存ロックファイルとpackage scripts、PJの仮想環境、または既存スクリプトを使う。

## 固有の注意

- Write imperative, present-tense commit messages (e.g., `Adjust bankbook parser for multi-page statements`). Pull requests should explain motivation, summarize behavioral changes, reference related tickets, and list manual checks performed. Include CSV diffs or API response samples whenever behavior shifts, exclude `.env` or credentials, and clean temporary…
- Store secrets in environment variables or secret managers compatible with your deployment target. Override Gemini behavior with `GEMINI_MODEL`, `GEMINI_DOCUMENT_MAX_MB`, and `GEMINI_CHUNK_PAGE_LIMIT`; a 413 response indicates the PDF still exceeds the configured chunk size. Ensure `GEMINI_API_KEY` stays valid, rotate it when needed, and verify rate limits b…
- `webapp/index.html`でのシングルページUIがRailway上のAPIにPOSTしCSVダウンロードをトリガー、`backend/scripts/analyze_pdf.py`でGemini解析を単体で確認できることを理解。環境変数の設定(`backend/app/config.py`)とGemini APIキーのローテーションロジックも確認済み。
- FAQに合算記帳(複数口座合算)は正常に読み取れない可能性がある旨を追記し、想定外データの注意喚起を追加。
- Web UIに`help.html`を追加し、ブラウザ上で使い方/FAQを参照可能に。JA/ゆうちょ大判PDFに備えてサイズ・画質の注意も追記し、UIヘッダーにもリンクを表示。入出金逆転検知の最終チェックを強化し、補正メモに基づいて残高差から欄を入れ替えるフォールバックを実装。
- ユーザから事実確認・作業証跡の明示を求められているため、作業していないのに「少し時間ください」等の曖昧な回答を禁止する。進捗は実測結果に基づいて報告する。
- ユーザは「エージェントが未テストの成果物は確認しない」方針を宣言。未検証のものは共有しない、もしくは明確に未検証と記述して要確認として扱う。
- `webapp/index.html`と`webapp/help.html`、`docs/USAGE.md`で注意事項を整理。PDFのみ対応・1口座=1ファイル・サーバー保存なし・合算記帳は非推奨と明記し、FAQからAzure/処理時間/API関連の項目を削除した。
- `parser.py` - Document type detection, asset building from OCR lines
- React + Vite app in `ledger_frontend/`. Builds to `webapp/ledger/` and communicates with `/api/ledger/*` endpoints.
- フロントエンドやバックエンドの変更をデプロイした後は、以下の手順で動作確認を行うこと。
- 追跡済み `.venv` はこのWindows環境では `/usr/bin/python.exe` を参照して起動できない。Codex同梱Pythonにはpytestがなく、`backend/requirements.txt` にもpytestが宣言されていないため、依存を勝手に追加せずテスト環境の正本確認を保留する。

## 変更手順

1. `git status --short` と対象ファイルを確認し、既存の未コミット差分を今回の変更へ混ぜない。
2. README、設定、CIから正本の構成とコマンドを確認する。
3. 最小差分で変更し、上記のうち変更に関係するコマンドを実行する。
4. Secret、既存設定、課金・外部更新への影響を確認する。
5. コミット・PR・デプロイ報告は日本語で簡潔に書く。

## 完了条件

- 変更に対応する検証が成功し、未実行項目には理由がある。
- 既存の未コミット差分とSecretが混入していない。
- 起動した開発サーバー、ブラウザ、監視プロセスを終了している。
- 本番反映を行った場合はURL、revision、主要画面またはAPIの確認結果を残している。

## CI

pytest自体が依存定義に含まれず再現可能なPythonテスト環境を構築できないため、CI追加対象外。テスト依存の正本を決めてから追加する。
