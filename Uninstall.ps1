# 右クリックメニュー「スタートアップへ登録」を解除する。
# スタートアップフォルダに作ったショートカット自体は消さない。
# 旧版がワイルドカード展開で大量に作った登録もあわせて掃除する。

$ErrorActionPreference = 'Stop'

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

$removed = Remove-AddToStartupEntries
Write-Host "削除した登録: $removed 件"
Write-Host ''
Write-Host '右クリックメニューを解除しました。' -ForegroundColor Green
Write-Host 'スタートアップフォルダ内のショートカットは残っています。不要なら手で消してください。'
Read-Host 'Enter キーで閉じます'
