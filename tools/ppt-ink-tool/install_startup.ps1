#requires -Version 5.1
<#
.SYNOPSIS
    为“极简 PPT 原生墨迹批注工具”创建当前用户的开机自启快捷方式，并立即静默启动。
.NOTES
    不需要管理员权限；只写入当前用户的“启动”文件夹。
    卸载：删除“启动”文件夹（Win+R 输入 shell:startup）中的“PPT原生墨迹批注.lnk”即可。
#>

$ErrorActionPreference = 'Stop'

$script = Join-Path $PSScriptRoot 'ppt_ink_tool.py'
if (-not (Test-Path -LiteralPath $script)) {
    throw "找不到 $script"
}

function Find-Pythonw {
    $cmd = Get-Command pythonw.exe -ErrorAction SilentlyContinue
    if ($cmd) { return $cmd.Source }

    $py = Get-Command py.exe -ErrorAction SilentlyContinue
    if ($py) {
        try {
            $exe = & $py.Source -3 -c "import sys; print(sys.executable)" 2>$null
            if ($exe) {
                $candidate = Join-Path (Split-Path $exe.Trim()) 'pythonw.exe'
                if (Test-Path -LiteralPath $candidate) { return $candidate }
            }
        } catch { }
    }
    return $null
}

$pythonw = Find-Pythonw
if (-not $pythonw) {
    throw '找不到 pythonw.exe。请先安装 Python 3（安装时勾选 “Add python.exe to PATH”）。'
}

$pythonExe = Join-Path (Split-Path $pythonw) 'python.exe'
if (Test-Path -LiteralPath $pythonExe) {
    & $pythonExe -c "import win32com.client" 2>$null
    if ($LASTEXITCODE -ne 0) {
        Write-Warning '尚未安装 pywin32。请先在本目录执行：pip install -r requirements.txt'
    }
}

$startup = [Environment]::GetFolderPath('Startup')
$lnkPath = Join-Path $startup 'PPT原生墨迹批注.lnk'

$shell = New-Object -ComObject WScript.Shell
$lnk = $shell.CreateShortcut($lnkPath)
$lnk.TargetPath = $pythonw
$lnk.Arguments = '"' + $script + '"'
$lnk.WorkingDirectory = $PSScriptRoot
$lnk.WindowStyle = 7          # 最小化运行，配合 pythonw 完全无窗口
$lnk.Description = '极简 PPT 原生墨迹批注工具（后台静默运行）'
$lnk.Save()

Write-Host "已创建开机自启快捷方式：$lnkPath"

# 如果已有实例在运行，重复启动会自动退出
Start-Process -FilePath $pythonw -ArgumentList ('"' + $script + '"') -WorkingDirectory $PSScriptRoot -WindowStyle Hidden
Write-Host '已尝试在后台启动（无窗口、无托盘）。进入 PowerPoint 全屏放映即可看到批注工具栏。'
