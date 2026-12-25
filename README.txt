MEETING CONTROL V1.2 ＋ QUICK CAPTURE V3.3　2026-12-25

1　QUICK CAPTUREのGitHubを先に更新（V3.2から）
src/main.js、src/meeting.js（新規）、src/onenote.js、package.json、package-lock.json
同じ階層で上書きし、GitHub Actionsの成功とV3.3表示を確認。
ソース一式を同梱。node_modules、distは含めていません。
既存の認証設定で使用するURL
https://black-pond-0a1e56410.2.azurestaticapps.net/
実際のQUICK CAPTUREのアドレスが違う場合は連携を使う前に確認してください。

2　MEETING-CONTROLのGitHubを更新（Azure版V1.1.2から）
web内のindex.html、meeting-note.js（新規）、sw.jsをリポジトリ直下に同時配置。
既存のconfig.js等は残す。Google Apps ScriptとPDFは従来版のまま。
https://happy-coast-06fe13f10.5.azurestaticapps.net/
各端末の同じブラウザで両アプリをオンライン起動。表示が古ければ入力を保存後、両アプリのタブを全て閉じて再起動。サイトデータ削除は避ける。
QUICK CAPTUREでMicrosoftログイン・OneNote接続設定を確認。必要なら「OneDriveから設定を取得」。

3　使い方
MEETING CONTROLで打合せ名称と議題等を入力し「OneNoteへ送信」。別タブでノート・セクションを選び、必要ならページタグ（例 P01 記録・事実）を選択。
会議名、日時、参加者、場所、目的、議題、確認事項、記録が入る。準備モードでは本文と手書きは含まない。
送信前にアカウントと保存先を確認し「登録して同期」。送信用の修正は元の議事録に戻らない。
同じ内容を再送すると新しいページになる。重複警告は同じブラウザ・同じアカウント・同じセクション・同じタイトルと本文の範囲。端末間で重複チェックは行わない。
会議IDと版を残す場合は先にMaster保存。OneNoteの登録だけではMasterに保存されない。
議事録の正本はMEETING CONTROLで従来どおり保存。OneNoteは送信時点の控え。PDFや手書き画像は添付しない。

4　圏外とトラブル時
両方のオフライン起動準備と端末内の送信先設定が必要。別タブの「オフラインで一旦保存」後はQUICK CAPTUREの「オンライン保存」で送信。
Microsoft再認証時も、受付済みなら未保存一覧を確認したうえで「オンライン保存」。応答不明なら先にOneNoteで該当ページの有無を確認する。
別タブが開かない場合はポップアップ許可、両アプリのバージョン、URLを確認。開いた送信画面は最新の入力を自動追従しない。取り直すには送信せず閉じて再度操作。
連携できない場合や設定未取得時はMEETING CONTROLの「端末に一時保存」を利用し、復旧後に議事録を開いて送る。
KNOWLEDGE NAVIGATOR側の取り込み設定は変更なし。OneNote側の対象を既存の方法で索引更新してから検索する。

ローカルChromiumで画面、端末保存と模擬認証・模擬送信を検証。実アカウント、実機、KNOWLEDGE NAVIGATORの索引確認は未実施。
