<#
.SYNOPSIS
    Muse log viewer 用の同梱Python (公式埋め込み版) をセットアップします。

.DESCRIPTION
    python.org の公式埋め込み版Pythonをダウンロードし、このフォルダ内の
    python フォルダへ展開します。システムへのインストールは行いません。
    初回だけインターネット接続が必要です。ダウンロード物は python.exe の
    Authenticode 署名 (Python Software Foundation) を検証してから使います。
    固定版フォールバック時は SHA256 も検証します。
#>
[CmdletBinding()]
param([switch]$Force)

$ErrorActionPreference = 'Stop'
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12

$Series = '3.13'
$FallbackVersion = '3.13.17'
$FallbackSha256 = '9e35319bffedab8b36ad44d8f377cb4f1733bcec257a0b6d04d94f01486ddb38'

$Root = Split-Path -Parent $MyInvocation.MyCommand.Path
$PythonDir = Join-Path $Root 'python'
$PythonExe = Join-Path $PythonDir 'python.exe'

function Get-CurrentVersion {
    if (-not (Test-Path $PythonExe)) { return $null }
    try {
        $Out = & $PythonExe --version 2>&1
        if ($Out -match '(\d+\.\d+\.\d+)') { return [version]$Matches[1] }
    } catch { }
    return $null
}

function Get-LatestVersion {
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
            throw "SHA256が一致しません。ダウンロードを中止しました。"
        }
        Write-Host 'SHA256検証OK'
    }

    $StagingDir = Join-Path $Root 'python.setup-tmp'
    if (Test-Path $StagingDir) { Remove-Item $StagingDir -Recurse -Force }
    Expand-Archive -Path $TempZip -DestinationPath $StagingDir -Force
    Remove-Item $TempZip -Force -ErrorAction SilentlyContinue

    $StagedExe = Join-Path $StagingDir 'python.exe'
    $Signature = Get-AuthenticodeSignature $StagedExe
    if ($Signature.Status -ne 'Valid' -or $Signature.SignerCertificate.Subject -notmatch 'Python Software Foundation') {
        Remove-Item $StagingDir -Recurse -Force -ErrorAction SilentlyContinue
        throw "python.exe の署名検証に失敗しました。セットアップを中止しました。"
    }
    Write-Host '署名検証OK'

    & $StagedExe -c "import sqlite3"
    if ($LASTEXITCODE -ne 0) {
        Remove-Item $StagingDir -Recurse -Force -ErrorAction SilentlyContinue
        throw '同梱Pythonの動作確認に失敗しました。セットアップを中止しました。'
    }

    if (Test-Path $PythonDir) {
        $BackupDir = Join-Path $Root 'python.backup'
        if (Test-Path $BackupDir) { Remove-Item $BackupDir -Recurse -Force }
        Move-Item $PythonDir $BackupDir
    }
    Move-Item $StagingDir $PythonDir
    Write-Host "同梱Python $Version を展開しました: $PythonDir"
}

$Current = Get-CurrentVersion
if ($Current -and -not $Force) {
    Write-Host "同梱Pythonはセットアップ済みです: $Current"
} else {
    $Latest = $null
    try { $Latest = Get-LatestVersion } catch { }
    if ($Latest) {
        Install-Python -Version $Latest
    } elseif (-not $Current) {
        Write-Host "最新版一覧を取得できないため、固定版 $FallbackVersion を使います。"
        Install-Python -Version $FallbackVersion -ExpectedSha256 $FallbackSha256
    } else {
        Write-Host "最新版一覧を取得できません。現在の同梱Python $Current のままにします。"
    }
}

& $PythonExe -c "import sqlite3, sys; print('Python', sys.version.split()[0], '/ sqlite', sqlite3.sqlite_version)"
if ($LASTEXITCODE -ne 0) { throw '同梱Pythonの動作確認に失敗しました。' }
Write-Host 'セットアップ完了。MuseLogViewer.bat で起動できます。'
