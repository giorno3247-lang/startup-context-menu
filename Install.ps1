# 右クリックメニュー「スタートアップへ登録」を現在のユーザー用に登録する。
# 管理者権限は不要（HKCU に書くため）。
# 注意: レジストリの "*" キーは PowerShell の -Path だとワイルドカード展開されるため、
# ここでは .NET の Registry API で文字列そのままのキー名として扱う。

$ErrorActionPreference = 'Stop'

$sourceScript = Join-Path $PSScriptRoot 'AddToStartup.ps1'
if (-not (Test-Path -LiteralPath $sourceScript)) {
    throw "AddToStartup.ps1 が同じフォルダにありません: $sourceScript"
}

if (Test-Path -LiteralPath 'C:\ika_Program_Files') {
    $installFolder = 'C:\ika_Program_Files\startup-context-menu'
} else {
    $installFolder = Join-Path $env:LOCALAPPDATA 'ika_Program_Files\startup-context-menu'
}

New-Item -ItemType Directory -Path $installFolder -Force | Out-Null
$installedScript = Join-Path $installFolder 'AddToStartup.ps1'
Copy-Item -LiteralPath $sourceScript -Destination $installedScript -Force

$sourceUninstall = Join-Path $PSScriptRoot 'Uninstall.ps1'
if (Test-Path -LiteralPath $sourceUninstall) {
    Copy-Item -LiteralPath $sourceUninstall -Destination (Join-Path $installFolder 'Uninstall.ps1') -Force
}

# 既存のスタートアップフォルダを開くショートカットも置いておく。
# explorer.exe に shell:startup を渡すだけなので、PC やユーザー名に依存しない。
$openStartupShortcut = Join-Path $installFolder 'スタートアップフォルダを開く.lnk'
$wshShell = New-Object -ComObject WScript.Shell
try {
    $shortcut = $wshShell.CreateShortcut($openStartupShortcut)
    $shortcut.TargetPath = Join-Path $env:SystemRoot 'explorer.exe'
    $shortcut.Arguments = 'shell:startup'
    $shortcut.Description = 'スタートアップフォルダ（shell:startup）を開く'
    $shortcut.IconLocation = "$env:SystemRoot\System32\shell32.dll,277"
    $shortcut.Save()
} finally {
    [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($wshShell)
}
Write-Host "作成しました: $openStartupShortcut"

# Install.ps1 のあるフォルダにも同じショートカットを置く（置き場所と違う場合のみ）。
if ($PSScriptRoot -ne $installFolder) {
    try {
        Copy-Item -LiteralPath $openStartupShortcut -Destination (Join-Path $PSScriptRoot 'スタートアップフォルダを開く.lnk') -Force
        Write-Host "作成しました: $(Join-Path $PSScriptRoot 'スタートアップフォルダを開く.lnk')"
    } catch {
        Write-Host "Install.ps1 のあるフォルダへショートカットを置けませんでした: $($_.Exception.Message)"
    }
}

function Remove-AddToStartupEntries {
    # 旧版の不具合対策:
    # PowerShell の -Path では "*" がワイルドカードとして展開され、
    # HKCU\Software\Classes 配下の大量のキーに AddToStartup が作られてしまった。
    # コマンドが AddToStartup.ps1 を指すものだけを掃除する。
    $removed = 0
    $classes = [Microsoft.Win32.Registry]::CurrentUser.OpenSubKey('Software\Classes', $true)
    if (-not $classes) { return 0 }
    try {
        foreach ($className in $classes.GetSubKeyNames()) {
            $shellKey = $null
            try {
                $shellKey = $classes.OpenSubKey("$className\shell", $true)
                if (-not $shellKey) { continue }
                if ($shellKey.GetSubKeyNames() -notcontains 'AddToStartup') { continue }
                $cmdKey = $shellKey.OpenSubKey('AddToStartup\command')
                $cmd = if ($cmdKey) { [string]$cmdKey.GetValue('') } else { '' }
                if ($cmdKey) { $cmdKey.Dispose() }
                # 自分が作ったものだけ消す（空コマンドの旧版残骸も対象）
                if ($cmd -like '*AddToStartup.ps1*' -or [string]::IsNullOrWhiteSpace($cmd)) {
                    $shellKey.DeleteSubKeyTree('AddToStartup', $false)
                    $removed++
                }
            } catch {
                # 読めないキーは飛ばす
            } finally {
                if ($shellKey) { $shellKey.Dispose() }
            }
        }
    } finally {
        $classes.Dispose()
    }
    return $removed
}

Write-Host '旧版の登録を掃除しています...'
$removed = Remove-AddToStartupEntries
Write-Host "掃除した旧登録: $removed 件"

$menuName = 'スタートアップへ登録'
$powershellExe = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'
# 引用符で囲んだ完全なコマンドにする（関連付けエラー対策）
$command = '"{0}" -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File "{1}" "%1"' -f $powershellExe, $installedScript

# ファイル全般(*) / フォルダ / ショートカット / exe の右クリックに出す
$classNames = @('*', 'Directory', 'lnkfile', 'exefile')

foreach ($className in $classNames) {
    $keyPath = "Software\Classes\$className\shell\AddToStartup"
    $key = [Microsoft.Win32.Registry]::CurrentUser.CreateSubKey($keyPath)
    try {
        $key.SetValue('', $menuName)
        $key.SetValue('Icon', "$env:SystemRoot\System32\shell32.dll,277")
        $commandKey = $key.CreateSubKey('command')
        try {
            $commandKey.SetValue('', $command)
        } finally {
            $commandKey.Dispose()
        }
    } finally {
        $key.Dispose()
    }
    Write-Host "登録しました: HKCU\$keyPath"
}

Write-Host ''
Write-Host '登録できました。' -ForegroundColor Green
Write-Host "スクリプトの置き場所: $installedScript"
Write-Host "コマンド: $command"
Write-Host ''
Write-Host '使い方: exe などを右クリック →「スタートアップへ登録」'
Write-Host 'Windows 11 では「その他のオプションを表示」の中に出る場合があります（Shift + F10 でも開けます）。'
Write-Host ''
Write-Host '解除するときは Uninstall.ps1 を実行してください。'
Read-Host 'Enter キーで閉じます'
