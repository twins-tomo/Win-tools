<#
.SYNOPSIS
    Mail Case Manager 用の同梱Python（公式埋め込み版）をセットアップします。

.DESCRIPTION
    python.org の公式埋め込み版Python (embeddable package) をダウンロードし、
    SHA256を検証して、このフォルダ内の python\ フォルダへ展開します。
    システムへのインストールは行いません。初回だけインターネット接続が必要です。

    MailCaseManager.bat は python\python.exe が無い場合にこのスクリプトを
    自動実行するので、通常は手動で実行する必要はありません。

.PARAMETER WithOutlookPst
    Outlook の PST/OST 読み取り用に pip と libpff-python-windows、
    .msg 読み取り用に extract-msg も同梱Pythonへ追加します。

.PARAMETER Force
    既に python\ フォルダがあっても再ダウンロードして入れ替えます。
#>
[CmdletBinding()]
param(
    [switch]$WithOutlookPst,
    [switch]$Force
)

$ErrorActionPreference = 'Stop'
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12

$PythonVersion = '3.13.17'
$ZipName = "python-$PythonVersion-embed-amd64.zip"
$DownloadUrl = "https://www.python.org/ftp/python/$PythonVersion/$ZipName"
# python.org 配布物の SHA256（2026-12-08 に実物で確認）
$ExpectedSha256 = '9e35319bffedab8b36ad44d8f377cb4f1733bcec257a0b6d04d94f01486ddb38'

$Root = Split-Path -Parent $MyInvocation.MyCommand.Path
$PythonDir = Join-Path $Root 'python'
$PythonExe = Join-Path $PythonDir 'python.exe'

if ((Test-Path $PythonExe) -and -not $Force) {
    Write-Host "同梱Pythonはセットアップ済みです: $PythonExe"
} else {
    $TempZip = Join-Path $env:TEMP $ZipName
    Write-Host "公式埋め込み版Python $PythonVersion をダウンロードしています..."
    Invoke-WebRequest -Uri $DownloadUrl -OutFile $TempZip -UseBasicParsing

    $ActualSha256 = (Get-FileHash -Path $TempZip -Algorithm SHA256).Hash.ToLower()
    if ($ActualSha256 -ne $ExpectedSha256) {
        Remove-Item $TempZip -Force -ErrorAction SilentlyContinue
        throw "SHA256が一致しません。ダウンロードを中止しました。 expected=$ExpectedSha256 actual=$ActualSha256"
    }
    Write-Host 'SHA256検証OK'

    $StagingDir = Join-Path $Root 'python.setup-tmp'
    if (Test-Path $StagingDir) { Remove-Item $StagingDir -Recurse -Force }
    Expand-Archive -Path $TempZip -DestinationPath $StagingDir -Force
    Remove-Item $TempZip -Force -ErrorAction SilentlyContinue

    if (Test-Path $PythonDir) {
        $BackupDir = Join-Path $Root 'python.backup'
        if (Test-Path $BackupDir) { Remove-Item $BackupDir -Recurse -Force }
        Move-Item $PythonDir $BackupDir
        Write-Host "既存の python フォルダを python.backup へ退避しました。"
    }
    Move-Item $StagingDir $PythonDir

    # site-packages を使えるようにする（任意ライブラリ追加用）
    $PthFile = Get-ChildItem $PythonDir -Filter 'python*._pth' | Select-Object -First 1
    if ($PthFile) {
        $Content = Get-Content $PthFile.FullName -Raw
        $Content = $Content -replace '#\s*import site', 'import site'
        Set-Content -Path $PthFile.FullName -Value $Content -Encoding ASCII
    }
    New-Item -ItemType Directory -Force -Path (Join-Path $PythonDir 'Lib\site-packages') | Out-Null
    Write-Host "同梱Pythonを展開しました: $PythonDir"
}

& $PythonExe -c "import sqlite3, sys; print('Python', sys.version.split()[0], '/ sqlite', sqlite3.sqlite_version)"
if ($LASTEXITCODE -ne 0) { throw '同梱Pythonの動作確認に失敗しました。' }

if ($WithOutlookPst) {
    Write-Host 'Outlook PST/MSG 用ライブラリを追加しています...'
    $GetPip = Join-Path $env:TEMP 'get-pip.py'
    Invoke-WebRequest -Uri 'https://bootstrap.pypa.io/get-pip.py' -OutFile $GetPip -UseBasicParsing
    & $PythonExe $GetPip --no-warn-script-location
    if ($LASTEXITCODE -ne 0) { throw 'pip の導入に失敗しました。' }
    & $PythonExe -m pip install --no-warn-script-location libpff-python-windows extract-msg
    if ($LASTEXITCODE -ne 0) { throw 'Outlook用ライブラリの導入に失敗しました。' }
    Write-Host 'Outlook PST/MSG 用ライブラリを追加しました。'
}

Write-Host 'セットアップ完了。MailCaseManager.bat で起動できます。'
