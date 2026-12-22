[CmdletBinding()]
param()

$ErrorActionPreference = 'Stop'
$script:QuickNoteExitCode = 0

# 统一使用 UTF-8，保证中文、符号和空行都按原样读入、按原样写入。
$utf8NoBom = New-Object System.Text.UTF8Encoding($false)
try {
    [Console]::OutputEncoding = $utf8NoBom
    [Console]::InputEncoding = $utf8NoBom
} catch {
    # 某些重定向环境不允许调整控制台编码；不影响文件本身的 UTF-8 写入。
}

function Write-ClosingHint {
    Write-Host ''
    Write-Host '  按任意键关闭窗口...' -ForegroundColor DarkGray
}

function Save-Note {
    param(
        [Parameter(Mandatory = $true)][AllowEmptyString()][string[]]$Lines,
        [Parameter(Mandatory = $true)][string]$Path
    )

    $directory = [System.IO.Path]::GetDirectoryName($Path)
    $encoding = New-Object System.Text.UTF8Encoding($false)
    $mutex = $null
    $hasHandle = $false
    $tempPath = $null

    try {
        # 同一时间只让一个 QuickNote 写入，避免并发运行时互相覆盖。
        $mutex = New-Object System.Threading.Mutex($false, 'Local\QuickNote.Markdown.Save')
        try {
            $hasHandle = $mutex.WaitOne(5000)
        } catch [System.Threading.AbandonedMutexException] {
            $hasHandle = $true
        }
        if (-not $hasHandle) {
            throw '另一个保存操作正忙，请稍后再试。'
        }

        $timestamp = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss', [System.Globalization.CultureInfo]::InvariantCulture)
        $existed = [System.IO.File]::Exists($Path)
        $existing = ''
        if ($existed) {
            $existing = [System.IO.File]::ReadAllText($Path, [System.Text.Encoding]::UTF8)
        }

        $entry = '## 保存时间：' + $timestamp + "`r`n`r`n" + ($Lines -join "`r`n") + "`r`n"

        if ([string]::IsNullOrEmpty($existing)) {
            $newText = '# 随手记' + "`r`n`r`n" + $entry
        } else {
            # 新记录与旧内容之间空一行；不改动旧记录的任何文字。
            # 从末尾逐个统计换行，CRLF 只算一次换行。
            $trailingBreaks = 0
            $index = $existing.Length - 1
            while ($index -ge 0) {
                if ($existing[$index] -eq "`n") {
                    $trailingBreaks++
                    $index--
                    if ($index -ge 0 -and $existing[$index] -eq "`r") {
                        $index--
                    }
                } elseif ($existing[$index] -eq "`r") {
                    $trailingBreaks++
                    $index--
                } else {
                    break
                }
            }
            if ($trailingBreaks -ge 2) {
                $separator = ''
            } elseif ($trailingBreaks -eq 1) {
                $separator = "`r`n"
            } else {
                $separator = "`r`n`r`n"
            }
            $newText = $existing + $separator + $entry
        }

        if (-not [System.IO.Directory]::Exists($directory)) {
            [void][System.IO.Directory]::CreateDirectory($directory)
        }

        # 先完整写入同目录的临时文件，再替换正式文件；写入失败时不破坏旧笔记。
        $tempPath = [System.IO.Path]::Combine($directory, '.QuickNote-' + [guid]::NewGuid().ToString('N') + '.tmp')
        $stream = New-Object System.IO.FileStream(
            $tempPath,
            [System.IO.FileMode]::CreateNew,
            [System.IO.FileAccess]::Write,
            [System.IO.FileShare]::None
        )
        try {
            $bytes = $encoding.GetBytes($newText)
            $stream.Write($bytes, 0, $bytes.Length)
            $stream.Flush($true)
        } finally {
            $stream.Dispose()
        }

        if ($existed) {
            [System.IO.File]::Replace($tempPath, $Path, [NullString]::Value)
        } else {
            [System.IO.File]::Move($tempPath, $Path)
        }
        $tempPath = $null

        return [pscustomobject]@{
            Path      = $Path
            Timestamp = $timestamp
            LineCount = $Lines.Count
        }
    } finally {
        if ($null -ne $tempPath -and [System.IO.File]::Exists($tempPath)) {
            try { [System.IO.File]::Delete($tempPath) } catch { }
        }
        if ($hasHandle) {
            $mutex.ReleaseMutex()
        }
        if ($null -ne $mutex) {
            $mutex.Dispose()
        }
    }
}

function Start-QuickNote {
    $notePath = Join-Path -Path $PSScriptRoot -ChildPath 'notes.md'
    try {
        $Host.UI.RawUI.WindowTitle = '随手记 - 输入 / 或 \ 保存并退出'
    } catch { }

    Write-Host ''
    Write-Host '  QUICK NOTE  /  随手记' -ForegroundColor Cyan
    Write-Host '  ------------------------------------------------------------' -ForegroundColor DarkGray
    Write-Host '  一行一句，想写多少行都可以。'
    Write-Host '  在最后单独输入 / 或 \ 并回车，就会保存并退出。'
    Write-Host '  也可以把 / 或 \ 直接写在最后一句的末尾。'
    Write-Host '  只去掉最后这个终止符，前面输入的斜杠、反斜杠都会保留。'
    Write-Host '  只有输入终止符并回车才会保存；中途关窗口或按 Ctrl+C 不保存。'
    Write-Host ''
    Write-Host '  笔记文件：' -NoNewline
    Write-Host $notePath -ForegroundColor DarkGray
    Write-Host ''

    $lines = New-Object 'System.Collections.Generic.List[string]'

    while ($true) {
        Write-Host '  记 > ' -ForegroundColor Cyan -NoNewline
        $line = [Console]::ReadLine()

        if ($null -eq $line) {
            Write-Host ''
            Write-Host ''
            Write-Host '  没有收到终止符，本次内容未保存。' -ForegroundColor Yellow
            Write-ClosingHint
            $script:QuickNoteExitCode = 0
            return
        }

        # 终止符 = 行末最后一个非空白字符是 / 或 \。
        # 它之前的文字照写，它之后的空白丢弃；行中间的斜杠不受影响。
        $tail = $line.TrimEnd()
        if ($tail.Length -gt 0) {
            $lastChar = $tail[$tail.Length - 1]
            if ($lastChar -eq '/' -or $lastChar -eq '\') {
                $beforeTerminator = $tail.Substring(0, $tail.Length - 1)
                if (-not [string]::IsNullOrWhiteSpace($beforeTerminator)) {
                    $lines.Add($beforeTerminator)
                }
                break
            }
        }

        $lines.Add($line)
    }

    $hasText = $false
    foreach ($item in $lines) {
        if (-not [string]::IsNullOrWhiteSpace($item)) {
            $hasText = $true
            break
        }
    }

    if (-not $hasText) {
        Write-Host ''
        Write-Host '  没有可保存的正文，笔记文件保持不变。' -ForegroundColor Yellow
        Write-ClosingHint
        $script:QuickNoteExitCode = 0
        return
    }

    try {
        $result = Save-Note -Lines $lines.ToArray() -Path $notePath
    } catch {
        Write-Host ''
        Write-Host ''
        Write-Host ('  保存失败：' + $_.Exception.Message) -ForegroundColor Red
        Write-Host '  原笔记文件没有被修改。' -ForegroundColor Yellow
        Write-ClosingHint
        $script:QuickNoteExitCode = 1
        return
    }

    Write-Host ''
    Write-Host ''
    Write-Host ('  已保存 {0} 行，保存时间 {1}' -f $result.LineCount, $result.Timestamp) -ForegroundColor Green
    Write-Host ('  ' + $result.Path) -ForegroundColor DarkGray
    Write-ClosingHint
    $script:QuickNoteExitCode = 0
}

try {
    Start-QuickNote
} catch {
    Write-Host ''
    Write-Host ('  出了点问题：' + $_.Exception.Message) -ForegroundColor Red
    Write-ClosingHint
    $script:QuickNoteExitCode = 1
}

exit $script:QuickNoteExitCode
