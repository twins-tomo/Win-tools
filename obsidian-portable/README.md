# Obsidian Portable

公式にはポータブル版がない Obsidian を、インストールせずにフォルダ単位で持ち運べる形にするためのスクリプト一式です。

公式インストーラーを実行せずに中身だけを展開して本体を取り出し、設定の保存先（APPDATA / LOCALAPPDATA）を同じフォルダ内の `Data` へ振り替えて起動します。PC 側の `%APPDATA%` に設定が残りません。

## 使い方

1. このフォルダの3ファイルを、ポータブル版を置きたいフォルダ（例: `D:\PortableApps\ObsidianPortable`）にコピーする
2. `Update-ObsidianPortable.bat` をダブルクリックする（初回は本体を作成、2回目以降は最新版へ更新）
3. 起動は `ObsidianPortable.bat` から行う

Vault 本体は通常どおり任意のフォルダに置けます。フォルダごと別の PC へコピーすれば、設定と Vault の一覧も一緒に持ち運べます。

## フォルダ構成

```
ObsidianPortable\
  ObsidianPortable.bat          起動用ランチャー
  Update-ObsidianPortable.bat   作成・更新用（ダブルクリック）
  Update-ObsidianPortable.ps1   作成・更新スクリプト本体
  App\                          Obsidian 本体（更新で入れ替え）
  Data\                         設定・キャッシュ（更新では触らない）
    Roaming\obsidian\           obsidian.json など
    Local\
  Backup\                       旧本体の退避先と更新履歴
```

## 更新の仕組み

- GitHub の公式リリース（obsidianmd/obsidian-releases）で最新版を確認し、新しい場合だけ公式インストーラーをダウンロードします
- ダウンロードしたインストーラーの電子署名を検証してから使います
- インストーラーは実行せず、7-Zip で中身（`app-64.7z` など）を展開して本体を取り出します
- 旧本体は `Backup` フォルダへ退避してから入れ替えるため、問題があれば戻せます
- `Data` フォルダには一切触れません

オプション（`Update-ObsidianPortable.bat` の後ろに付けられます）:

| オプション | 内容 |
|---|---|
| `-PortableDir <フォルダ>` | ポータブル版を置くフォルダを指定（既定はスクリプトのあるフォルダ） |
| `-Architecture x64\|ARM64\|x86` | アーキテクチャ（既定は x64） |
| `-Force` | バージョンが同じでも入れ替える |
| `-CloseObsidian` | 起動中なら自動で終了して更新する |
| `-BackupKeep <数>` | 旧本体バックアップの保持世代数（既定は1） |
| `-Launch` | 更新後に起動する |

## 注意

- Obsidian 本体の自動更新は、設定でオフにすることをおすすめします。アプリ内更新で書き換わったファイルは、次回のこのスクリプトでの更新時に公式版へ戻ります。更新はこのスクリプトに一本化してください
- 要件: Windows 10/11、Windows PowerShell 5.1 以降、インターネット接続。管理者権限は不要です
- 7-Zip がインストールされていない場合は、公式の単体版コンソールを作業フォルダへ自動でダウンロードして使います
- 作業用に一時フォルダへ約 1.5 GB の空き容量が必要です

## ライセンス

MIT License（このスクリプト一式について。Obsidian 本体は公式サイトからダウンロードするもので、同梱していません）
