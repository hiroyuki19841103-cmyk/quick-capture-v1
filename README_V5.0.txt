QUICK CAPTURE V5.0 ｜ V4.0からの更新
既存GitHubの同じ位置へ次のファイルを追加・上書き。既存の接続設定とワークフローは維持してください。
新規 src/reset.js、src/reset.css
更新 src/main.js、src/capture-notes.js、src/note-templates.js、src/meeting/view.html、package.json、package-lock.json
Azureのビルド完了後、全タブを閉じてオンラインで起動し、V5.0とオフライン起動準備完了を確認。GAS更新不要。
ローカルビルドは Node 22.12以上で npm ci → npm run build。出力先 dist。

思考起動装置は必要な欄だけ入力。保存する場合はOneNoteの送信先を選択。瞬間整理術へのコピーはタイトルを空の起点へ、本文を改行単位で追記。原稿は残ります。
瞬間整理術では1行1件で追加し、分類、関与、処置を任意選択。今やるは最大1件。再タップで解除。転記は1件ずつ。タスクとOneNoteは起点・分類等も本文に含めるので送信前に確認。思考起動装置には項目文だけ転記します。
トップへ戻ると同じタブ内で再開可能。再読み込みやタブ終了で整理中の内容は消えます。整理画面の破棄は他画面の原稿・転記済みの控え・同期待ちデータに影響しません。
