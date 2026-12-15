<#
.SYNOPSIS
    Mail Case Manager 用の同梱Python(公式埋め込み版)をセットアップ／自動更新します。

.DESCRIPTION
    python.org の公式埋め込み版Python (embeddable package) をダウンロードし、
    このフォルダ内の python\ フォルダへ展開します。システムへのインストールは
    行いません。初回だけインターネット接続が必要です。

    MailCaseManager.bat は起動のたびにこのスクリプトを -CheckUpdate 付きで呼び、
    1日1回だけ 3.13 系の最新パッチ版を確認して、新しければ自動で入れ替えます
    (追加済みの site-packages は引き継ぎます。旧フォルダは python.backup へ退避)。
    オフライン等で確認できない場合は、今の同梱Pythonのまま起動を続けます。

    ダウンロード物は python.exe の Authenticode 署名(Python Software Foundation)
    を検証してから使います。固定版フォールバック時は SHA256 も検証します。

.PARAMETER CheckUpdate
    同梱Pythonがあれば、1日1回だけ更新確認を行います(無ければ新規セットアップ)。

.PARAMETER WithOutlookPst
    Outlook の PST/OST 読み取り用に pip と libpff-python-windows、
    .msg 読み取り用に extract-msg も同梱Pythonへ追加します。

.PARAMETER Force
    既に python\ フォルダがあっても最新版を再ダウンロードして入れ替えます。
#>
[CmdletBinding()]
param(
    [switch]$CheckUpdate,
    [switch]$WithOutlookPst,
    [switch]$Force
)

$ErrorActionPreference = 'Stop'
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12

$Series = '3.13'
# 一覧取得に失敗したときの固定フォールバック(2026-12-08 に実物で確認)
$FallbackVersion = '3.13.17'
$FallbackSha256 = '9e35319bffedab8b36ad44d8f377cb4f1733bcec257a0b6d04d94f01486ddb38'

$Root = Split-Path -Parent $MyInvocation.MyCommand.Path
$PythonDir = Join-Path $Root 'python'
$PythonExe = Join-Path $PythonDir 'python.exe'
$StampFile = Join-Path $Root '.python-update-check'

function Get-CurrentVersion {
    if (-not (Test-Path $PythonExe)) { return $null }
    try {
        $Out = & $PythonExe --version 2>&1
        if ($Out -match '(\d+\.\d+\.\d+)') { return [version]$Matches[1] }
    } catch { }
    return $null
}

function Get-LatestVersion {
    # python.org の配布一覧から 3.13 系の最新パッチ版を探し、
    # 埋め込み版zipが実際に存在するものだけを採用する
    $Listing = (Invoke-WebRequest -Uri 'https://www.python.org/ftp/python/' -UseBasicParsing -TimeoutSec 20).Content
    $Patches = [regex]::Matches($Listing, 'href="3\.13\.(\d+)/"') |
        ForEach-Object { [int]$_.Groups[1].Value } | Sort-Object -Descending
    foreach ($Patch in $Patches) {
        $Version = "$Series.$Patch"
        $Url = "https://www.python.org/ftp/python/$Version/python-$Version-embed-amd64.zip"
        try {
            Invoke-WebRequest -Uri $Url -Method Head -UseBasicParsing -TimeoutSec 20 | Out-Null
            return $Version
        } catch { continue }
    }
    return $null
}

function Install-Python {
    param([string]$Version, [string]$ExpectedSha256)

    $ZipName = "python-$Version-embed-amd64.zip"
    $DownloadUrl = "https://www.python.org/ftp/python/$Version/$ZipName"
    $TempZip = Join-Path $env:TEMP $ZipName
    Write-Host "公式埋め込み版Python $Version をダウンロードしています..."
    Invoke-WebRequest -Uri $DownloadUrl -OutFile $TempZip -UseBasicParsing -TimeoutSec 180

    if ($ExpectedSha256) {
        $ActualSha256 = (Get-FileHash -Path $TempZip -Algorithm SHA256).Hash.ToLower()
        if ($ActualSha256 -ne $ExpectedSha256) {
            Remove-Item $TempZip -Force -ErrorAction SilentlyContinue
            throw "SHA256が一致しません。ダウンロードを中止しました。 expected=$ExpectedSha256 actual=$ActualSha256"
        }
        Write-Host 'SHA256検証OK'
    }

    $StagingDir = Join-Path $Root 'python.setup-tmp'
    if (Test-Path $StagingDir) { Remove-Item $StagingDir -Recurse -Force }
    Expand-Archive -Path $TempZip -DestinationPath $StagingDir -Force
    Remove-Item $TempZip -Force -ErrorAction SilentlyContinue

    # python.exe の署名を検証してから使う
    $StagedExe = Join-Path $StagingDir 'python.exe'
    $Signature = Get-AuthenticodeSignature $StagedExe
    if ($Signature.Status -ne 'Valid' -or $Signature.SignerCertificate.Subject -notmatch 'Python Software Foundation') {
        Remove-Item $StagingDir -Recurse -Force -ErrorAction SilentlyContinue
        throw "python.exe の署名検証に失敗しました(Status: $($Signature.Status))。更新を中止しました。"
    }
    Write-Host '署名検証OK'

    # site-packages を使えるようにする(任意ライブラリ追加用)
    $PthFile = Get-ChildItem $StagingDir -Filter 'python*._pth' | Select-Object -First 1
    if ($PthFile) {
        $Content = Get-Content $PthFile.FullName -Raw
        $Content = $Content -replace '#\s*import site', 'import site'
        Set-Content -Path $PthFile.FullName -Value $Content -Encoding ASCII
    }
    New-Item -ItemType Directory -Force -Path (Join-Path $StagingDir 'Lib\site-packages') | Out-Null

    # 既存の site-packages(pip や Outlook用ライブラリ)を引き継ぐ
    $OldSitePackages = Join-Path $PythonDir 'Lib\site-packages'
    if (Test-Path $OldSitePackages) {
        Copy-Item (Join-Path $OldSitePackages '*') (Join-Path $StagingDir 'Lib\site-packages') -Recurse -Force -ErrorAction SilentlyContinue
    }

    & $StagedExe -c "import sqlite3"
    if ($LASTEXITCODE -ne 0) {
        Remove-Item $StagingDir -Recurse -Force -ErrorAction SilentlyContinue
        throw '新しい同梱Pythonの動作確認に失敗しました。更新を中止しました。'
    }

    if (Test-Path $PythonDir) {
        $BackupDir = Join-Path $Root 'python.backup'
        if (Test-Path $BackupDir) { Remove-Item $BackupDir -Recurse -Force }
        Move-Item $PythonDir $BackupDir
        Write-Host '既存の python フォルダを python.backup へ退避しました。'
    }
    Move-Item $StagingDir $PythonDir
    Write-Host "同梱Python $Version を展開しました: $PythonDir"
}

$Current = Get-CurrentVersion

if ($Current -and -not $Force -and -not $CheckUpdate -and -not $WithOutlookPst) {
    Write-Host "同梱Pythonはセットアップ済みです: $Current"
} elseif ($Current -and $CheckUpdate -and -not $Force) {
    $Due = $true
    if (Test-Path $StampFile) {
        $LastCheck = (Get-Item $StampFile).LastWriteTime
        if ((Get-Date) - $LastCheck -lt [timespan]::FromHours(24)) { $Due = $false }
    }
    if ($Due) {
        try {
            $Latest = Get-LatestVersion
            if ($Latest -and [version]$Latest -gt $Current) {
                Write-Host "同梱Pythonを $Current から $Latest へ更新します。"
                Install-Python -Version $Latest
            } elseif ($Latest) {
                Write-Host "同梱Pythonは最新です: $Current"
            } else {
                throw '最新版一覧を取得できませんでした'
            }
            # 確認できたときだけスタンプを書く。先に書くと、
            # 失敗しても24時間再試行されなくなる。
            Set-Content -Path $StampFile -Value (Get-Date -Format 'yyyy-MM-dd HH:mm:ss') -Encoding ASCII
        } catch {
            # オフライン等では今の同梱Pythonのまま続行する。
            # スタンプは書かないので次回起動時に再試行する。
            Write-Host "更新確認ができませんでした($($_.Exception.Message))。現在の同梱Python $Current で続行し、次回起動時に再試行します。"
        }
    }
} else {
    # 新規セットアップ、または -Force での入れ替え
    $Latest = $null
    try { $Latest = Get-LatestVersion } catch { }
    if ($Latest) {
        Install-Python -Version $Latest
        Set-Content -Path $StampFile -Value (Get-Date -Format 'yyyy-MM-dd HH:mm:ss') -Encoding ASCII -ErrorAction SilentlyContinue
    } elseif (-not $Current) {
        Write-Host "最新版一覧を取得できないため、固定版 $FallbackVersion を使います。"
        Install-Python -Version $FallbackVersion -ExpectedSha256 $FallbackSha256
        Set-Content -Path $StampFile -Value (Get-Date -Format 'yyyy-MM-dd HH:mm:ss') -Encoding ASCII -ErrorAction SilentlyContinue
    } else {
        # 確認できていないのでスタンプは書かず、次回再試行する
        Write-Host "最新版一覧を取得できません。現在の同梱Python $Current のままにし、次回起動時に再試行します。"
    }
}

& $PythonExe -c "import sqlite3, sys; print('Python', sys.version.split()[0], '/ sqlite', sqlite3.sqlite_version)"
if ($LASTEXITCODE -ne 0) { throw '同梱Pythonの動作確認に失敗しました。' }

if ($WithOutlookPst) {
    Write-Host 'Outlook PST/MSG 用ライブラリを追加しています...'
    $GetPip = Join-Path $env:TEMP 'get-pip.py'
    Invoke-WebRequest -Uri 'https://bootstrap.pypa.io/get-pip.py' -OutFile $GetPip -UseBasicParsing -TimeoutSec 60
    & $PythonExe $GetPip --no-warn-script-location
    if ($LASTEXITCODE -ne 0) { throw 'pip の導入に失敗しました。' }
    & $PythonExe -m pip install --no-warn-script-location libpff-python-windows extract-msg
    if ($LASTEXITCODE -ne 0) { throw 'Outlook用ライブラリの導入に失敗しました。' }
    Write-Host 'Outlook PST/MSG 用ライブラリを追加しました。'
}

Write-Host 'セットアップ完了。MailCaseManager.bat で起動できます。'
