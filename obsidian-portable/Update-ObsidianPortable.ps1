<#
.SYNOPSIS
    Obsidian のポータブル版を新規作成 / 最新版にアップデートします。

.DESCRIPTION
    公式にはポータブル版がない Obsidian を、インストールせずに
    フォルダ単位で持ち運べる形にします。

    ユーザーデータ (Data フォルダ) には一切触れず、プログラム本体
    (App フォルダ) だけを公式の最新版に入れ替えるため、設定や
    Vault の一覧などはそのまま引き継がれます。
    (Vault 本体は通常どおり任意のフォルダに置けます)

    処理の流れ:
      1. 現在のバージョンを確認 (App がなければ新規作成)
      2. GitHub の obsidianmd/obsidian-releases で最新版を確認
      3. 公式インストーラ (Obsidian-<バージョン>.exe) をダウンロードし、
         電子署名が有効であることを検証
      4. インストーラを実行せず、7-Zip で中身を展開して
         Obsidian 本体 (app-64.7z など) を取り出す
      5. 旧 App フォルダを Backup フォルダへ退避してから、新版に入れ替え
         (失敗したら自動で旧版に戻します)
      6. Data フォルダは最初から最後まで読み書きしません

    起動は同梱の ObsidianPortable.bat から行ってください。
    APPDATA / LOCALAPPDATA を Data フォルダへ振り替えて起動するため、
    設定が PC 側の %APPDATA% に残りません。

    インストーラの内部構造 (2026-12 時点 v1.15.1 で実地に確認済み):
      Obsidian-<バージョン>.exe (NSIS / Universal)
        └ $PLUGINSDIR\app-64.7z    (x64)
          $PLUGINSDIR\app-arm64.7z (ARM64)
          $PLUGINSDIR\app-32.7z    (x86)
            └ Obsidian.exe + resources\ など

.PARAMETER PortableDir
    ポータブル版を置くフォルダ (App / Data / Backup を作る場所)。
    省略時は、このスクリプトのあるフォルダを使います。

.PARAMETER Architecture
    x64 (既定) / ARM64 / x86。PC のアーキテクチャに合わせてください。

.PARAMETER Force
    バージョンが同じでも入れ替えを実行します。

.PARAMETER CloseObsidian
    対象フォルダの Obsidian が起動中だった場合、自動で終了してから更新します。
    指定しない場合は、終了してよいか確認します (応答できない環境では中断します)。

.PARAMETER BackupKeep
    残しておく旧プログラム本体のバックアップ世代数 (既定: 1)。

.PARAMETER KeepWorkFiles
    ダウンロード・展開した作業ファイルを指定フォルダに残します (デバッグ用)。

.PARAMETER Launch
    更新後に ObsidianPortable.bat 経由で Obsidian を起動します。

.EXAMPLE
    .\Update-ObsidianPortable.ps1
    スクリプトのあるフォルダにポータブル版を作成 / 更新します。

.EXAMPLE
    .\Update-ObsidianPortable.ps1 -PortableDir "D:\PortableApps\ObsidianPortable" -CloseObsidian -Launch
    フォルダを指定し、起動中なら自動で閉じて更新し、最後に起動します。

.NOTES
    要件: Windows 10/11, Windows PowerShell 5.1 以降, インターネット接続
          作業用に一時フォルダへ約 1.5 GB の空き容量が必要です。
          管理者権限は不要です (インストールは行いません)。
          7-Zip は、インストール済みのものがあればそれを使い、
          なければ公式の単体版コンソール (7-Zip Extra) を作業フォルダへ
          自動でダウンロードして使います。
    注意: Obsidian 本体の自動更新は、設定でオフにすることをおすすめします。
          アプリ内更新で書き換わったファイルは、次回のこのスクリプトでの
          更新時に公式版へ戻ります。更新はこのスクリプトに一本化してください。
    Version: 1.0.0
#>
[CmdletBinding()]
param(
    [string]$PortableDir,
    [ValidateSet('x64', 'ARM64', 'x86')]
    [string]$Architecture = 'x64',
    [switch]$Force,
    [switch]$CloseObsidian,
    [int]$BackupKeep = 1,
    [switch]$KeepWorkFiles,
    [switch]$Launch
)

Set-StrictMode -Version 2.0
$ErrorActionPreference = 'Stop'
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12

function Write-Step {
    param([string]$Message)
    Write-Host ""
    Write-Host "== $Message" -ForegroundColor Cyan
}

function Get-ObsidianVersion {
    param([string]$ExePath)
    if (-not (Test-Path -LiteralPath $ExePath)) { return $null }
    $ver = (Get-Item -LiteralPath $ExePath).VersionInfo.FileVersion
    if ($ver) { return $ver.Trim() }
    return $null
}

function ConvertTo-Version {
    param([string]$Text)
    if (-not $Text) { return $null }
    $m = [regex]::Match($Text, '\d+(\.\d+){1,3}')
    if (-not $m.Success) { return $null }
    return [version]$m.Value
}

function Find-SevenZip {
    # インストール済みの 7-Zip (7z.exe / 7za.exe) を探す
    $candidates = @()
    $cmd = Get-Command '7z.exe' -ErrorAction SilentlyContinue
    if ($cmd) { $candidates += $cmd.Source }
    $cmdA = Get-Command '7za.exe' -ErrorAction SilentlyContinue
    if ($cmdA) { $candidates += $cmdA.Source }
    foreach ($pf in @($env:ProgramFiles, ${env:ProgramFiles(x86)})) {
        if ($pf) {
            $candidates += (Join-Path $pf '7-Zip\7z.exe')
            $candidates += (Join-Path $pf '7-Zip\7za.exe')
        }
    }
    foreach ($c in $candidates) {
        if ($c -and (Test-Path -LiteralPath $c)) { return $c }
    }
    return $null
}

function Get-SevenZipBootstrap {
    param([string]$ToolsDir)
    # 7zr.exe (公式・単体) で 7-Zip Extra を展開し、7za.exe を得る
    New-Item -ItemType Directory -Path $ToolsDir -Force | Out-Null
    $zr = Join-Path $ToolsDir '7zr.exe'
    Write-Host "7-Zip が見つからないため、公式の単体版をダウンロードします"
    Invoke-WebRequest -Uri 'https://www.7-zip.org/a/7zr.exe' -OutFile $zr -UseBasicParsing

    $page = Invoke-WebRequest -Uri 'https://www.7-zip.org/download.html' -UseBasicParsing
    $m = [regex]::Match($page.Content, 'a/(7z\d+-extra\.7z)')
    if (-not $m.Success) {
        throw "7-Zip Extra のダウンロード先を特定できませんでした。https://www.7-zip.org/ から 7-Zip をインストールしてから再実行してください。"
    }
    $extraPath = Join-Path $ToolsDir $m.Groups[1].Value
    Invoke-WebRequest -Uri "https://www.7-zip.org/a/$($m.Groups[1].Value)" -OutFile $extraPath -UseBasicParsing
    $extraDir = Join-Path $ToolsDir 'extra'
    & $zr 'x' "-o$extraDir" '-y' $extraPath | Out-Null
    if ($LASTEXITCODE -gt 1) {
        throw "7-Zip Extra の展開に失敗しました (終了コード: $LASTEXITCODE)。"
    }
    $sub = switch ($env:PROCESSOR_ARCHITECTURE) {
        'AMD64' { 'x64' }
        'ARM64' { 'arm64' }
        default { '' }
    }
    $zaDir = if ($sub) { Join-Path $extraDir $sub } else { $extraDir }
    $za = Join-Path $zaDir '7za.exe'
    if (-not (Test-Path -LiteralPath $za)) {
        throw "7za.exe の取得に失敗しました。7-Zip をインストールしてから再実行してください。"
    }
    return $za
}

function Expand-With7z {
    param(
        [string]$SevenZip,
        [string]$Archive,
        [string]$OutDir,
        [string]$LogFile
    )
    New-Item -ItemType Directory -Path $OutDir -Force | Out-Null
    $output = & $SevenZip 'x' "-o$OutDir" '-y' $Archive 2>&1
    if ($LogFile) { $output | Add-Content -LiteralPath $LogFile -Encoding UTF8 }
    if ($LASTEXITCODE -gt 1) {
        throw "7-Zip での展開に失敗しました (終了コード: $LASTEXITCODE / 対象: $Archive)。詳細は作業フォルダのログを確認してください。"
    }
}

# ---------------------------------------------------------------------------
# 1. Portable フォルダの決定
# ---------------------------------------------------------------------------
Write-Step "Obsidian Portable の場所を確認しています"

if (-not $PortableDir) { $PortableDir = $PSScriptRoot }
New-Item -ItemType Directory -Path $PortableDir -Force | Out-Null
$PortableDir = (Resolve-Path -LiteralPath $PortableDir).Path

$appDir      = Join-Path $PortableDir 'App'
$obsidianExe = Join-Path $appDir 'Obsidian.exe'
$dataDir     = Join-Path $PortableDir 'Data'
$backupRoot  = Join-Path $PortableDir 'Backup'

Write-Host "対象フォルダ: $PortableDir"
$currentVersion = Get-ObsidianVersion -ExePath $obsidianExe
$isNewInstall = -not $currentVersion
if ($isNewInstall) {
    Write-Host "App フォルダがないため、新規作成します。"
} else {
    Write-Host "現在のバージョン: $currentVersion"
}

# ---------------------------------------------------------------------------
# 2. 起動中チェック
# ---------------------------------------------------------------------------
$running = @(Get-Process -Name 'Obsidian' -ErrorAction SilentlyContinue |
    Where-Object {
        try { $_.Path -and $_.Path.StartsWith($PortableDir, [System.StringComparison]::OrdinalIgnoreCase) }
        catch { $false }
    })
if ($running.Count -gt 0) {
    Write-Step "このフォルダの Obsidian が起動中です"
    $doClose = $CloseObsidian.IsPresent
    if (-not $doClose) {
        try {
            $ans = Read-Host "終了して更新を続けますか? [y/N]"
            $doClose = ($ans -match '^(y|yes)$')
        } catch {
            $doClose = $false
        }
    }
    if (-not $doClose) {
        throw "更新を中断しました。Obsidian をすべて閉じてから再実行してください (自動で閉じる場合は -CloseObsidian を指定)。"
    }
    $running | ForEach-Object { [void]$_.CloseMainWindow() }
    $deadline = (Get-Date).AddSeconds(15)
    while ((Get-Date) -lt $deadline) {
        $still = @(Get-Process -Name 'Obsidian' -ErrorAction SilentlyContinue |
            Where-Object { try { $_.Path -and $_.Path.StartsWith($PortableDir, [System.StringComparison]::OrdinalIgnoreCase) } catch { $false } })
        if ($still.Count -eq 0) { break }
        Start-Sleep -Seconds 1
    }
    $still = @(Get-Process -Name 'Obsidian' -ErrorAction SilentlyContinue |
        Where-Object { try { $_.Path -and $_.Path.StartsWith($PortableDir, [System.StringComparison]::OrdinalIgnoreCase) } catch { $false } })
    if ($still.Count -gt 0) {
        $still | Stop-Process -Force
        Start-Sleep -Seconds 1
    }
    Write-Host "Obsidian を終了しました。"
}

# ---------------------------------------------------------------------------
# 3. 最新バージョンの確認 (GitHub 公式リリース)
# ---------------------------------------------------------------------------
Write-Step "最新の公式リリースを確認しています"
$release = Invoke-RestMethod -Uri 'https://api.github.com/repos/obsidianmd/obsidian-releases/releases/latest' -UseBasicParsing -TimeoutSec 30 -Headers @{ 'User-Agent' = 'ObsidianPortableUpdater' }
$latestVersion = ConvertTo-Version $release.tag_name
$installerAsset = @($release.assets | Where-Object { $_.name -match '^Obsidian-[\d.]+\.exe$' }) | Select-Object -First 1
if (-not $latestVersion -or -not $installerAsset) {
    throw "最新リリースの情報を取得できませんでした (タグ: $($release.tag_name))。"
}
Write-Host "最新の公式リリース: $latestVersion ($($installerAsset.name))"

if (-not $isNewInstall -and -not $Force) {
    $curVer = ConvertTo-Version $currentVersion
    if ($curVer -and $latestVersion -le $curVer) {
        Write-Host ""
        Write-Host "すでに最新版です ($currentVersion)。更新は不要でした。" -ForegroundColor Green
        return
    }
}

# ---------------------------------------------------------------------------
# 4. 作業フォルダの準備と 7-Zip の用意
# ---------------------------------------------------------------------------
$stamp   = Get-Date -Format 'yyyyMMdd_HHmmss'
$workDir = Join-Path ([System.IO.Path]::GetTempPath()) "ObsidianPortableUpdate_$stamp"
if ($KeepWorkFiles) {
    $workDir = Join-Path $backupRoot "work_$stamp"
}
New-Item -ItemType Directory -Path $workDir -Force | Out-Null
$sevenZipLog = Join-Path $workDir '7zip.log'

$tempDrive = Get-PSDrive -Name ([System.IO.Path]::GetPathRoot($workDir).TrimEnd(':\')) -ErrorAction SilentlyContinue
if ($tempDrive -and $tempDrive.Free -lt 1.5GB) {
    Write-Warning "作業フォルダのあるドライブの空き容量が 1.5 GB 未満です。展開に失敗する可能性があります。"
}

Write-Step "展開ツール (7-Zip) を用意しています"
$sevenZip = Find-SevenZip
if ($sevenZip) {
    Write-Host "7-Zip: $sevenZip"
} else {
    $sevenZip = Get-SevenZipBootstrap -ToolsDir (Join-Path $workDir 'tools')
    Write-Host "7-Zip (単体版): $sevenZip"
}

# ---------------------------------------------------------------------------
# 5. 公式インストーラのダウンロードと署名検証
# ---------------------------------------------------------------------------
$installerPath = Join-Path $workDir $installerAsset.name

Write-Step "公式インストーラをダウンロードしています"
Write-Host "URL: $($installerAsset.browser_download_url)"
Invoke-WebRequest -Uri $installerAsset.browser_download_url -OutFile $installerPath -UseBasicParsing
$sizeMB = [math]::Round((Get-Item -LiteralPath $installerPath).Length / 1MB, 1)
Write-Host "ダウンロード完了 ($sizeMB MB)"

Write-Step "ダウンロードしたファイルの署名を確認しています"
$sig = Get-AuthenticodeSignature -LiteralPath $installerPath
if ($sig.Status -ne 'Valid' -or $sig.SignerCertificate.Subject -notmatch 'Dynalist|Obsidian') {
    throw "署名の検証に失敗しました (状態: $($sig.Status))。ダウンロードしたファイルを信用できないため、中断します。"
}
Write-Host "署名 OK: $($sig.SignerCertificate.Subject)"

# ---------------------------------------------------------------------------
# 6. インストーラを実行せずに展開し、Obsidian 本体を取り出す
# ---------------------------------------------------------------------------
Write-Step "インストーラを展開して Obsidian 本体を取り出しています (実行はしません)"

$appArchiveNames = @{
    'x64'   = 'app-64.7z'
    'ARM64' = 'app-arm64.7z'
    'x86'   = 'app-32.7z'
}
$step1 = Join-Path $workDir 'step1'
New-Item -ItemType Directory -Path $step1 -Force | Out-Null
$output = & $sevenZip 'e' "-o$step1" '-y' '-r' $installerPath $appArchiveNames[$Architecture] 2>&1
$output | Add-Content -LiteralPath $sevenZipLog -Encoding UTF8
if ($LASTEXITCODE -gt 1) {
    throw "インストーラの展開に失敗しました (終了コード: $LASTEXITCODE)。詳細は作業フォルダのログを確認してください。"
}
$appArchive = Join-Path $step1 $appArchiveNames[$Architecture]
if (-not (Test-Path -LiteralPath $appArchive)) {
    throw "インストーラの中に $($appArchiveNames[$Architecture]) が見つかりませんでした。インストーラの形式が変わった可能性があります。"
}

$newAppDir = Join-Path $workDir 'newApp'
Expand-With7z -SevenZip $sevenZip -Archive $appArchive -OutDir $newAppDir -LogFile $sevenZipLog
$newExe = Join-Path $newAppDir 'Obsidian.exe'
if (-not (Test-Path -LiteralPath $newExe)) {
    throw "展開したファイルの中に Obsidian 本体 (Obsidian.exe) が見つかりませんでした。"
}
$newVersion = Get-ObsidianVersion -ExePath $newExe
Write-Host "新しいバージョン: $newVersion"

if (-not $isNewInstall -and -not $Force) {
    $curVer = ConvertTo-Version $currentVersion
    $newVer = ConvertTo-Version $newVersion
    if ($curVer -and $newVer -and $newVer -le $curVer) {
        Write-Host ""
        Write-Host "ダウンロードした本体は現在のバージョン以下でした ($currentVersion)。入れ替えは行いません。" -ForegroundColor Green
        if (-not $KeepWorkFiles) { Remove-Item -LiteralPath $workDir -Recurse -Force -ErrorAction SilentlyContinue }
        return
    }
}

# ---------------------------------------------------------------------------
# 7. 本体の入れ替え (Data フォルダには触りません)
# ---------------------------------------------------------------------------
Write-Step "プログラム本体を入れ替えています (ユーザーデータはそのまま残ります)"
New-Item -ItemType Directory -Path $backupRoot -Force | Out-Null
New-Item -ItemType Directory -Path $dataDir -Force | Out-Null

$oldAppBackup = $null
if (-not $isNewInstall) {
    $oldAppBackup = Join-Path $backupRoot ("App_{0}_{1}" -f $currentVersion, $stamp)
    Move-Item -LiteralPath $appDir -Destination $oldAppBackup
    Write-Host "旧本体の退避先: $oldAppBackup"
}
try {
    Copy-Item -LiteralPath $newAppDir -Destination $appDir -Recurse -Force
    $copiedVersion = Get-ObsidianVersion -ExePath $obsidianExe
    if (-not $copiedVersion -or $copiedVersion -ne $newVersion) {
        throw "コピー後のバージョン確認に失敗しました (期待: $newVersion / 実際: $copiedVersion)。"
    }
} catch {
    Write-Warning "入れ替えに失敗したため、旧本体に戻します: $($_.Exception.Message)"
    if (Test-Path -LiteralPath $appDir) { Remove-Item -LiteralPath $appDir -Recurse -Force }
    if ($oldAppBackup) { Move-Item -LiteralPath $oldAppBackup -Destination $appDir }
    throw "更新に失敗しました。旧バージョン ($currentVersion) のまま元に戻してあります。"
}

# 古いバックアップの世代管理
if ($BackupKeep -ge 0) {
    $oldBackups = @(Get-ChildItem -LiteralPath $backupRoot -Directory -Filter 'App_*' -ErrorAction SilentlyContinue |
        Sort-Object CreationTime -Descending)
    if ($oldBackups.Count -gt $BackupKeep) {
        $oldBackups | Select-Object -Skip $BackupKeep | ForEach-Object {
            Write-Host "古いバックアップを削除します: $($_.FullName)"
            Remove-Item -LiteralPath $_.FullName -Recurse -Force
        }
    }
}

# 履歴
$historyFile = Join-Path $backupRoot 'update-history.txt'
$fromText = if ($isNewInstall) { '(新規)' } else { $currentVersion }
"{0}  {1} -> {2}" -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $fromText, $newVersion |
    Add-Content -LiteralPath $historyFile -Encoding UTF8

# 後片付け
if (-not $KeepWorkFiles) {
    Remove-Item -LiteralPath $workDir -Recurse -Force -ErrorAction SilentlyContinue
}

Write-Host ""
if ($isNewInstall) {
    Write-Host "ポータブル版を作成しました: Obsidian $newVersion" -ForegroundColor Green
} else {
    Write-Host "更新が完了しました: $currentVersion -> $newVersion" -ForegroundColor Green
}
Write-Host "起動は ObsidianPortable.bat から行ってください (設定は Data フォルダに保存されます)。"
Write-Host "ユーザーデータ (Data フォルダ) は変更していないため、設定や Vault の一覧はそのまま使えます。"
if ($oldAppBackup) {
    Write-Host "問題があれば、Backup フォルダ内の旧本体 ($oldAppBackup) を App に戻すと元に戻せます。"
}

if ($Launch) {
    $launcher = Join-Path $PortableDir 'ObsidianPortable.bat'
    if (Test-Path -LiteralPath $launcher) {
        Start-Process -FilePath $launcher
    } else {
        Write-Warning "ObsidianPortable.bat が見つからないため、起動をスキップしました。"
    }
}
