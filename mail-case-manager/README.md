# Mail Case Manager（メール案件管理）

Sylpheed / Thunderbird / Becky! / Outlook に取り込み済みのメールを読み取り、
スレッド単位で「案件」として管理する、ローカルPC専用の小さなWebアプリです。
メールで来た依頼が埋もれてしまう問題への対策として作りました。

## 特徴

- **参照形式**: 元のメールや添付ファイルはコピーしません。保存するのは
  件名・差出人・日時などのメタデータ、検索用の本文テキスト、そして
  「原本がどこにあるか」という参照情報だけです。
- **移動に追従**: メールソフト側でメールをサブフォルダへ移動しても、
  再スキャン時に Message-ID（無い場合は内容ハッシュ）で照合して
  保存場所を自動更新します。案件のステータスやメモはそのまま残ります。
- **重複統合**: 同じメールが Sylpheed と Thunderbird の両方にあっても
  1件に統合し、保存場所を両方記録します。
- **案件管理**: ステータス（未対応／対応中／保留／完了）、優先度、期限、
  メモ、タグ、全文検索（件名・差出人・本文）、期限超過と新着返信の表示。
- **ローカルのみ**: Web画面は `127.0.0.1` だけに待ち受けます。
  外部サーバーへの送信は一切ありません。認証もないので、
  ポートを外部に公開しないでください。

## 対応形式

| メールソフト | 読み取るもの | 指定するパス |
|---|---|---|
| Sylpheed | MH形式（1メール1ファイル） | メールボックスのフォルダ（例: `%APPDATA%\Sylpheed\Mailboxes\Mail`） |
| Thunderbird | mbox形式 / Maildir形式 | プロファイル内の `Mail` / `ImapMail` フォルダ、またはプロファイルフォルダ |
| Becky! | `.bmf` ファイル（`#Attach` の添付参照にも対応） | データフォルダ（`.mb` フォルダを含む場所） |
| Outlook | `.pst` / `.ost` ファイル、または `.eml` / `.msg` のフォルダ | PST/OSTファイル、またはフォルダ |

## 制限（先に書いておきます）

- Outlook の PST/OST を読むには任意ライブラリ `pypff` が必要です。
  同梱Pythonへ入れる場合は
  `powershell -ExecutionPolicy Bypass -File Setup-MailCaseManager.ps1 -WithOutlookPst`
  を実行してください（pip と `libpff-python-windows`、`extract-msg` を追加します）。
  それ以外の3ソフトは標準ライブラリだけで動きます。
- 新しい Outlook（Microsoft Store版）は PST を持たないため対象外です。
  従来の Outlook（classic）の PST/OST を指定してください。
- 参照形式のため、メールソフト側で原本を削除すると添付は開けなくなります
  （本文テキストと案件データは残り、検索もできます）。
- スキャンは手動です（画面のボタン、または `scan` コマンド）。
  メールソフトの受信や振り分けの後で再スキャンしてください。
- 返信は普段のメールソフトから行ってください。このアプリは管理専用です。
- 実Windows環境・実メールボックスでの動作は未検証です。
  Becky! の `.bmf` 形式は Mozilla の Becky! インポーター
  （nsBeckyMail.cpp）の仕様に基づいて実装しています。

## 使い方

前提: なし（Pythonの事前インストールは不要です）。

1. `MailCaseManager.bat` をダブルクリックする。
   初回だけ、公式の埋め込み版Python（3.13系、約11MB）を python.org から
   ダウンロードして署名を検証し、フォルダ内の `python\` へ展開します
   （初回のみインターネット接続が必要。システムへのインストールはしません）。
   起動のたびに1日1回だけ3.13系の最新パッチ版を確認し、新しければ
   自動で入れ替えます（追加済みライブラリは引き継ぎ、旧フォルダは
   `python.backup` へ退避。オフライン時は今の版のまま起動します）。
2. ブラウザで `http://127.0.0.1:8765/` が開きます。
3. 「メールソース」画面で、使っているメールソフトのフォルダを追加します。
4. 「スキャン」を押すと取り込まれ、案件一覧に表示されます。
5. 案件を開いてステータス・期限・メモを付けます。
   メールをサブフォルダへ移動したら、再スキャンで場所が追従します。

データはスクリプト隣の `data/` フォルダ（SQLite）に保存されます。
フォルダごとコピーすればバックアップ・移行できます。

コマンドラインでも操作できます（同梱Pythonを使う場合）。

```
python\python.exe mail_case_manager.py add-source --type sylpheed --path "C:\path\to\Mail" --name 仕事用
python\python.exe mail_case_manager.py scan
python\python.exe mail_case_manager.py stats
```

システムにPython 3.10以上が入っている場合は、そちらで
`python mail_case_manager.py serve` と起動することもできます。

## テスト

合成メールボックス（Sylpheed / Thunderbird / Becky! / Outlook）で、
取り込み・重複統合・サブフォルダ移動への追従を検証しています。

```
python -m unittest discover -s tests -v
```
