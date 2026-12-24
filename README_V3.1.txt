QUICK CAPTURE V3.1 / 2026-12-24
V3.0.2からの変更ファイル（GitHub / Viteビルド用）
src/main.js
src/capture-notes.js
src/note-templates.js
src/onenote.js
src/styles.css
package.json
package-lock.json

LOCALのみ「なし（自由入力）」「思考起動装置」を選択可能。
思考起動トリガーと00〜10の記入欄。各欄任意。空テンプレート送信対応。
既存のオフライン保存・同期経路を使用。既存接続設定・保存キーは変更なし。
送信先変更で非対応の入力済みテンプレートは保持し、送信を拒否する。
MYSELF・全景の従来テンプレートと案件登録条件は維持。

本ZIPはソース一式。依存パッケージ取得不可のためdistは同梱しない。
GitHubの既存ビルド、または npm ci && npm run build で生成すること。
JS構文チェック、OneNote HTML生成の簡易テスト済み。実機・Graph通信・オフライン実動作未検証。
