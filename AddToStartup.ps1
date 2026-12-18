param(
    [Parameter(Mandatory = $true, Position = 0)]
    [string]$TargetPath
)

$ErrorActionPreference = 'Stop'

Add-Type -AssemblyName System.Windows.Forms

function Show-Message {
    param(
        [string]$Text,
        [string]$Title = 'スタートアップへ登録',
        [System.Windows.Forms.MessageBoxIcon]$Icon = [System.Windows.Forms.MessageBoxIcon]::Information
    )
    [void][System.Windows.Forms.MessageBox]::Show(
        $Text,
        $Title,
        [System.Windows.Forms.MessageBoxButtons]::OK,
        $Icon
    )
}

try {
    if (-not (Test-Path -LiteralPath $TargetPath)) {
        throw "対象が見つかりません:`n$TargetPath"
    }

    $target = Get-Item -LiteralPath $TargetPath
    $startupFolder = [Environment]::GetFolderPath('Startup')

    if ([string]::IsNullOrWhiteSpace($startupFolder)) {
        throw 'スタートアップフォルダを取得できませんでした。'
    }

    if (-not (Test-Path -LiteralPath $startupFolder)) {
        New-Item -ItemType Directory -Path $startupFolder -Force | Out-Null
    }

    $shell = New-Object -ComObject WScript.Shell

    # すでにショートカットなら、そのままスタートアップへコピーする
    if (-not $target.PSIsContainer -and $target.Extension -ieq '.lnk') {
        $destination = Join-Path $startupFolder $target.Name

        if ([IO.Path]::GetFullPath($target.FullName) -ieq [IO.Path]::GetFullPath($destination)) {
            Show-Message "すでにスタートアップフォルダの中にあります:`n$destination"
            exit 0
        }

        Copy-Item -LiteralPath $target.FullName -Destination $destination -Force
        Show-Message "スタートアップへ登録しました:`n$destination"
        exit 0
    }

    $baseName = if ($target.PSIsContainer) {
        $target.Name
    } else {
        [IO.Path]::GetFileNameWithoutExtension($target.Name)
    }

    if ([string]::IsNullOrWhiteSpace($baseName)) {
        $baseName = 'Shortcut'
    }

    # 同名ショートカットがある場合:
    #  - 同じ対象を指していれば上書き更新
    #  - 別の対象を指していれば「名前 (2).lnk」のように分ける
    $shortcutPath = Join-Path $startupFolder ($baseName + '.lnk')
    $number = 2

    while (Test-Path -LiteralPath $shortcutPath) {
        try {
            $existing = $shell.CreateShortcut($shortcutPath)
            if ($existing.TargetPath -ieq $target.FullName) {
                break
            }
        } catch {
            break
        }

        $shortcutPath = Join-Path $startupFolder ("{0} ({1}).lnk" -f $baseName, $number)
        $number++
    }

    $shortcut = $shell.CreateShortcut($shortcutPath)
    $shortcut.TargetPath = $target.FullName

    if ($target.PSIsContainer) {
        $shortcut.WorkingDirectory = $target.FullName
    } elseif ($target.DirectoryName) {
        $shortcut.WorkingDirectory = $target.DirectoryName
    }

    $shortcut.Description = "スタートアップ: $($target.Name)"
    $shortcut.Save()

    Show-Message "スタートアップへ登録しました:`n$shortcutPath"
}
catch {
    Show-Message $_.Exception.Message 'スタートアップへ登録' ([System.Windows.Forms.MessageBoxIcon]::Error)
    exit 1
}
