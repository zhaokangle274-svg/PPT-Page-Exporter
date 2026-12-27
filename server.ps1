# PPT 单页导出器 · 本地服务（PowerPoint 引擎渲染）
# 启动方式：双击同目录下的「启动PPT导出器.cmd」

$ErrorActionPreference = 'Stop'

$script:Root        = $PSScriptRoot
$script:DataDir     = Join-Path $env:LOCALAPPDATA 'PPTExporter'
$script:LogFile     = Join-Path $script:DataDir 'server.log'
$script:SessionFile = Join-Path $script:DataDir 'session.json'
$script:ConfigFile  = Join-Path $script:DataDir 'config.json'
$script:ThumbDir    = Join-Path $env:TEMP ('ppt-exporter-thumbs-' + $PID)
$script:SourceDir   = Join-Path $env:TEMP ('ppt-exporter-src-' + $PID)

$script:Port        = 0
$script:Token       = ''
$script:ShouldExit  = $false
$script:LastActive  = Get-Date
$script:Listener    = $null

$script:PptApp      = $null
$script:OwnPpt      = $false
$script:Pres        = $null
$script:CurPath     = ''
$script:CurName     = ''
$script:SlideCount  = 0
$script:SlideW      = 960.0
$script:SlideH      = 540.0
$script:ThumbFiles  = @{}
$script:Stamp       = 0
$script:FolderPickerReady = $false

$script:DefFolder   = Join-Path ([Environment]::GetFolderPath('MyPictures')) 'PPT导出'
$script:Cfg         = @{ folder = $script:DefFolder; format = 'png'; width = 1920 }

# ============================================================
# 日志 / 提示
# ============================================================
function Write-Log([string]$msg) {
    try {
        if (-not (Test-Path -LiteralPath $script:DataDir)) { New-Item -ItemType Directory -Path $script:DataDir -Force | Out-Null }
        $line = '[{0:HH:mm:ss}] {1}' -f (Get-Date), $msg
        Add-Content -LiteralPath $script:LogFile -Value $line -Encoding UTF8
    } catch { }
}

function Show-Fatal([string]$msg) {
    try {
        Add-Type -AssemblyName System.Windows.Forms
        [void][System.Windows.Forms.MessageBox]::Show($msg, 'PPT 单页导出器', 'OK', 'Error')
    } catch {
        try { (New-Object -ComObject WScript.Shell).Popup($msg, 0, 'PPT 单页导出器', 16) | Out-Null } catch { }
    }
}

# ============================================================
# 配置
# ============================================================
function Load-Config {
    try {
        if (Test-Path -LiteralPath $script:ConfigFile) {
            $c = Get-Content -LiteralPath $script:ConfigFile -Raw -Encoding UTF8 | ConvertFrom-Json
            if ($c.folder) { $script:Cfg.folder = [string]$c.folder }
            if ($c.format -eq 'jpg' -or $c.format -eq 'png') { $script:Cfg.format = [string]$c.format }
            if ($c.width) { $script:Cfg.width = [int]$c.width }
        }
    } catch { }
}

function Save-Config {
    try {
        [IO.File]::WriteAllText($script:ConfigFile, ($script:Cfg | ConvertTo-Json), (New-Object System.Text.UTF8Encoding $false))
    } catch { }
}

# ============================================================
# HTTP 响应
# ============================================================
function Send-Bytes($ctx, [byte[]]$bytes, [string]$ctype, [int]$code = 200, [string]$cache = 'no-store') {
    $resp = $ctx.Response
    $resp.StatusCode = $code
    $resp.ContentType = $ctype
    $resp.ContentLength64 = $bytes.Length
    try { $resp.Headers['Cache-Control'] = $cache } catch { }
    if ($bytes.Length -gt 0) { $resp.OutputStream.Write($bytes, 0, $bytes.Length) }
}

function Send-Json($ctx, $obj, [int]$code = 200) {
    $json = $obj | ConvertTo-Json -Depth 6 -Compress
    Send-Bytes $ctx ([Text.Encoding]::UTF8.GetBytes($json)) 'application/json; charset=utf-8' $code
}

function Send-File($ctx, [string]$file, [string]$ctype, [string]$cache = 'no-store') {
    if (-not (Test-Path -LiteralPath $file)) { Send-Json $ctx @{ ok = $false; error = '文件不存在' } 404; return }
    $bytes = [IO.File]::ReadAllBytes($file)
    Send-Bytes $ctx $bytes $ctype 200 $cache
}

function Read-BodyText($ctx) {
    $sr = New-Object System.IO.StreamReader($ctx.Request.InputStream, [Text.Encoding]::UTF8)
    try { return $sr.ReadToEnd() } finally { $sr.Close() }
}

function Read-Json($ctx) {
    $t = Read-BodyText $ctx
    if ([string]::IsNullOrWhiteSpace($t)) { return @{} }
    return ($t | ConvertFrom-Json)
}

# ============================================================
# PowerPoint COM
# ============================================================
# 注意：PowerPoint 是单实例应用。如果用户自己已经打开了 PowerPoint，
# New-Object 会“接入”用户正在用的那个进程，而不是另起一个。
# 因此必须记住这个实例是不是我们自己拉起来的：只有自己拉起来的，退出时才允许 Quit，
# 否则会把用户正在编辑的 PowerPoint 一起关掉。
function Get-PptApp {
    if ($null -ne $script:PptApp) {
        try { $null = $script:PptApp.Version; return $script:PptApp }
        catch {
            # 句柄已失效（例如用户中途关掉了 PowerPoint）
            $script:PptApp = $null; $script:Pres = $null; $script:OwnPpt = $false
        }
    }
    $before = @(Get-Process POWERPNT -ErrorAction SilentlyContinue | ForEach-Object { $_.Id })
    $app = New-Object -ComObject PowerPoint.Application
    Start-Sleep -Milliseconds 250
    $after = @(Get-Process POWERPNT -ErrorAction SilentlyContinue | ForEach-Object { $_.Id })
    $script:OwnPpt = (@($after | Where-Object { $before -notcontains $_ }).Count -gt 0)
    # 接入用户已有实例时不改动它的设置
    if ($script:OwnPpt) { try { $app.DisplayAlerts = 1 } catch { } }
    $script:PptApp = $app
    Write-Log ("PowerPoint ready (ownProcess=$($script:OwnPpt))")
    return $script:PptApp
}

function Reset-PptApp {
    if ($null -ne $script:PptApp) {
        if ($script:OwnPpt) { try { $script:PptApp.Quit() } catch { } }
        try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($script:PptApp) } catch { }
    }
    $script:PptApp = $null
    $script:Pres = $null
    $script:OwnPpt = $false
}

function Close-Presentation {
    if ($null -ne $script:Pres) {
        try { $script:Pres.Close() } catch { }
        try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($script:Pres) } catch { }
    }
    $script:Pres = $null
    $script:SlideCount = 0
    $script:CurName = ''
    $script:CurPath = ''
    $script:ThumbFiles = @{}
}

function Open-Presentation([string]$path, [string]$origName) {
    Close-Presentation
    $app = Get-PptApp
    $pres = $app.Presentations.Open($path, -1, 0, 0)
    try {
        $cnt = [int]$pres.Slides.Count
        if ($cnt -le 0) { throw '这个演示文稿里没有幻灯片' }
        $sw = [double]$pres.PageSetup.SlideWidth
        $sh = [double]$pres.PageSetup.SlideHeight
        if ($sw -le 0 -or $sh -le 0) { $sw = 960.0; $sh = 540.0 }

        if (Test-Path -LiteralPath $script:ThumbDir) { Remove-Item -LiteralPath $script:ThumbDir -Recurse -Force }
        New-Item -ItemType Directory -Path $script:ThumbDir -Force | Out-Null

        $tw = 1440
        $th = [int][math]::Round($tw * $sh / $sw)
        if ($th -lt 1) { $th = 810 }
        $pres.Export($script:ThumbDir, 'JPG', $tw, $th)

        $files = @(Get-ChildItem -LiteralPath $script:ThumbDir -File | Sort-Object { [int]([regex]::Match($_.Name, '\d+').Value) })
        if ($files.Count -lt $cnt) { throw ('生成预览失败（仅得到 ' + $files.Count + ' / ' + $cnt + ' 页缩略图）') }

        $map = @{}
        for ($i = 1; $i -le $cnt; $i++) { $map[$i] = $files[$i - 1].FullName }

        $script:Pres = $pres
        $script:SlideCount = $cnt
        $script:SlideW = $sw
        $script:SlideH = $sh
        $script:CurName = $origName
        $script:CurPath = $path
        $script:ThumbFiles = $map
        $script:Stamp = [DateTime]::Now.Ticks
    } catch {
        try { $pres.Close() } catch { }
        throw
    }
}

# ============================================================
# 接口处理
# ============================================================
function Save-UploadBody($ctx, [string]$dest) {
    $fs = [IO.File]::Create($dest)
    try { $ctx.Request.InputStream.CopyTo($fs) } finally { $fs.Close() }
}

function Handle-Open($ctx) {
    $rawName = $ctx.Request.Headers['X-File-Name']
    $origName = '演示文稿.pptx'
    if ($rawName) {
        try { $origName = [uri]::UnescapeDataString($rawName) } catch { $origName = $rawName }
    }
    $origName = [IO.Path]::GetFileName($origName)
    if ([string]::IsNullOrWhiteSpace($origName)) { $origName = '演示文稿.pptx' }
    $ext = [IO.Path]::GetExtension($origName).ToLower()
    if (@('.ppt', '.pptx', '.pps', '.ppsx', '.pptm', '.potx') -notcontains $ext) {
        Send-Json $ctx @{ ok = $false; error = '仅支持 PPT 文件（.pptx / .ppt / .ppsx）' } 400; return
    }

    if (-not (Test-Path -LiteralPath $script:SourceDir)) { New-Item -ItemType Directory -Path $script:SourceDir -Force | Out-Null }
    $dest = Join-Path $script:SourceDir ('current' + $ext)
    try { Save-UploadBody $ctx $dest } catch { Send-Json $ctx @{ ok = $false; error = ('接收文件失败：' + $_.Exception.Message) } 500; return }

    if (-not (Test-Path -LiteralPath $dest) -or (Get-Item -LiteralPath $dest).Length -lt 1000) {
        Send-Json $ctx @{ ok = $false; error = '文件为空或上传不完整' } 400; return
    }

    $sw = [Diagnostics.Stopwatch]::StartNew()
    try {
        try { Open-Presentation $dest $origName }
        catch {
            # 第一次失败（常见于用户中途关掉了 PowerPoint 导致 COM 失效）：换新实例再试一次
            Write-Log ('open attempt 1 failed: ' + $_.Exception.Message)
            try { Close-Presentation } catch { }
            Reset-PptApp
            Open-Presentation $dest $origName
        }
    } catch {
        try { Close-Presentation } catch { }
        Send-Json $ctx @{ ok = $false; error = ('无法打开该 PPT：' + $_.Exception.Message) } 500; return
    }
    $sw.Stop()
    Write-Log ("opened '$origName' slides=$($script:SlideCount) size=$($script:SlideW)x$($script:SlideH) in $($sw.ElapsedMilliseconds)ms")

    $slides = @()
    for ($i = 1; $i -le $script:SlideCount; $i++) {
        $slides += @{ n = $i; thumb = ("/thumbs/{0}?v={1}" -f $i, $script:Stamp) }
    }
    Send-Json $ctx @{
        ok          = $true
        fileName    = $origName
        slideCount  = $script:SlideCount
        slideWidth  = $script:SlideW
        slideHeight = $script:SlideH
        slides      = $slides
        stamp       = [string]$script:Stamp
        ms          = [int]$sw.ElapsedMilliseconds
    }
}

function Handle-ExportOne($ctx) {
    $d = Read-Json $ctx
    if ($null -eq $script:Pres) { Send-Json $ctx @{ ok = $false; error = '请先载入 PPT 文件' } 400; return }

    # 文件版本校验：每个窗口载入文件时都会拿到一个 stamp。
    # 如果服务端当前文件已被另一个窗口 / 另一次「打开 PPT」替换，就拒绝导出，
    # 避免把另一个文件的第 N 页当成这个文件的第 N 页导出去（或误报页码超出范围）。
    $reqStamp = ''
    try { if ($d.PSObject.Properties['stamp'] -and $null -ne $d.stamp) { $reqStamp = [string]$d.stamp } } catch { }
    if ($reqStamp -ne '' -and $reqStamp -ne [string]$script:Stamp) {
        Send-Json $ctx @{ ok = $false; error = '此窗口的预览已过期：服务里的文件已被更换，请重新点「打开 PPT」载入这份文件后再导出' } 409; return
    }

    $slide = 0
    try { $slide = [int]$d.slide } catch { }
    if ($slide -lt 1 -or $slide -gt $script:SlideCount) { Send-Json $ctx @{ ok = $false; error = ('页码超出范围：' + $slide) } 400; return }

    $fmt = ([string]$d.format).ToLower()
    if ($fmt -ne 'jpg' -and $fmt -ne 'jpeg' -and $fmt -ne 'png') { $fmt = 'png' }

    $width = 1920
    try { $width = [int]$d.width } catch { }
    if ($width -lt 320) { $width = 1920 }
    if ($width -gt 7680) { $width = 7680 }

    $folder = ''
    try { $folder = [string]$d.folder } catch { }
    $folder = $folder.Trim().Trim('"')
    $folder = [Environment]::ExpandEnvironmentVariables($folder)
    if ([string]::IsNullOrWhiteSpace($folder) -or -not ($folder -match '^[A-Za-z]:[\\/]' -or $folder.StartsWith('\\'))) {
        Send-Json $ctx @{ ok = $false; error = '保存位置无效：请填写完整路径，例如 D:\PPT导出' } 400; return
    }
    try { [void][IO.Directory]::CreateDirectory($folder) }
    catch { Send-Json $ctx @{ ok = $false; error = ('无法创建保存文件夹：' + $_.Exception.Message) } 400; return }

    $prefix = ''
    try { $prefix = [string]$d.prefix } catch { }
    $prefix = [regex]::Replace($prefix, '[\\/:*?"<>|\x00-\x1F]', '').Trim()
    $prefix = $prefix.TrimEnd('.')
    if ([string]::IsNullOrWhiteSpace($prefix)) {
        $prefix = [IO.Path]::GetFileNameWithoutExtension($script:CurName)
        if ([string]::IsNullOrWhiteSpace($prefix)) { $prefix = '幻灯片' }
    }

    $pad = [math]::Max(2, ([string]$script:SlideCount).Length)
    $num = $slide.ToString('D' + $pad)
    if ($fmt -eq 'png') { $ext = 'png'; $filter = 'PNG' } else { $ext = 'jpg'; $filter = 'JPG' }
    $name = "${prefix}_第${num}页.${ext}"
    $outPath = Join-Path $folder $name
    $h = [int][math]::Round($width * $script:SlideH / $script:SlideW)
    if ($h -lt 1) { $h = $width }

    try {
        if (Test-Path -LiteralPath $outPath) { Remove-Item -LiteralPath $outPath -Force }
        $script:Pres.Slides.Item($slide).Export($outPath, $filter, $width, $h)
    } catch {
        # 可能是 PowerPoint 被中途关掉：重新打开当前文件再试一次
        Write-Log ('export attempt 1 failed: ' + $_.Exception.Message)
        try {
            $srcPath = $script:CurPath; $srcName = $script:CurName
            Reset-PptApp
            Open-Presentation $srcPath $srcName
            if (Test-Path -LiteralPath $outPath) { Remove-Item -LiteralPath $outPath -Force }
            $script:Pres.Slides.Item($slide).Export($outPath, $filter, $width, $h)
        } catch {
            try { Close-Presentation } catch { }
            Send-Json $ctx @{ ok = $false; error = ('导出失败：' + $_.Exception.Message) } 500; return
        }
    }
    if (-not (Test-Path -LiteralPath $outPath)) { Send-Json $ctx @{ ok = $false; error = '导出失败：没有生成文件' } 500; return }

    Send-Json $ctx @{ ok = $true; file = $name; path = $outPath; folder = $folder; width = $width; height = $h }
}

function Handle-SelectFolder($ctx) {
    $d = Read-Json $ctx
    $cur = ''
    if ($d -and $d.PSObject.Properties['current']) { $cur = [string]$d.current }

    if (-not $script:FolderPickerReady) {
        try {
            Add-Type -Path (Join-Path $script:Root 'FolderPick.cs')
            $script:FolderPickerReady = $true
        } catch { Write-Log ('Add-Type FolderPick failed: ' + $_.Exception.Message) }
    }

    $init = $cur
    if ([string]::IsNullOrWhiteSpace($init) -or -not (Test-Path -LiteralPath $init)) { $init = $script:Cfg.folder }

    if ($script:FolderPickerReady) {
        try {
            $path = [FolderPick]::Pick('选择导出图片的保存位置', $init)
            Send-Json $ctx @{ ok = $true; path = $path; cancelled = ($null -eq $path) }
            return
        } catch { Write-Log ('FolderPick.Pick failed: ' + $_.Exception.Message) }
    }

    # 兜底：WinForms 文件夹对话框
    try {
        Add-Type -AssemblyName System.Windows.Forms
        $fbd = New-Object System.Windows.Forms.FolderBrowserDialog
        $fbd.Description = '选择导出图片的保存位置'
        if ($init -and (Test-Path -LiteralPath $init)) { $fbd.SelectedPath = $init }
        $r = $fbd.ShowDialog()
        $path = $null
        if ($r -eq [System.Windows.Forms.DialogResult]::OK) { $path = $fbd.SelectedPath }
        Send-Json $ctx @{ ok = $true; path = $path; cancelled = ($null -eq $path) }
    } catch {
        Send-Json $ctx @{ ok = $false; error = ('无法打开文件夹选择框，请直接在下方的输入框里填写保存路径'); }
    }
}

function Handle-OpenFolder($ctx) {
    $d = Read-Json $ctx
    $p = ''
    if ($d -and $d.PSObject.Properties['path']) { $p = [string]$d.path }
    if ([string]::IsNullOrWhiteSpace($p) -or -not (Test-Path -LiteralPath $p)) { Send-Json $ctx @{ ok = $false; error = '文件夹不存在' } 400; return }
    try { Start-Process -FilePath 'explorer.exe' -ArgumentList ('"' + $p + '"'); Send-Json $ctx @{ ok = $true } }
    catch { Send-Json $ctx @{ ok = $false; error = $_.Exception.Message } 500 }
}

function Handle-SaveConfig($ctx) {
    $d = Read-Json $ctx
    if ($d) {
        if ($d.PSObject.Properties['folder']) {
            $f = ([string]$d.folder).Trim()
            if (-not [string]::IsNullOrWhiteSpace($f)) { $script:Cfg.folder = $f }
        }
        if ($d.PSObject.Properties['format']) {
            $fm = ([string]$d.format).ToLower()
            if ($fm -eq 'png' -or $fm -eq 'jpg') { $script:Cfg.format = $fm }
        }
        if ($d.PSObject.Properties['width']) {
            $w = [int]$d.width
            if ($w -ge 640 -and $w -le 7680) { $script:Cfg.width = $w }
        }
    }
    Save-Config
    Send-Json $ctx @{ ok = $true }
}

# ============================================================
# 路由
# ============================================================
function Handle-Request($ctx) {
    $script:LastActive = Get-Date
    $req = $ctx.Request
    $path = $req.Url.AbsolutePath
    $method = $req.HttpMethod

    if ($path.StartsWith('/api/')) {
        $tk = $req.Headers['X-Token']
        if ($tk -ne $script:Token) { Send-Json $ctx @{ ok = $false; error = 'unauthorized' } 403; return }
    }

    if ($path -eq '/' -or $path -eq '/index.html') {
        Send-File $ctx (Join-Path $script:Root 'ui.html') 'text/html; charset=utf-8'
        return
    }
    if ($path -eq '/api/ping') { Send-Json $ctx @{ ok = $true; app = 'ppt-exporter'; pid = $PID }; return }
    if ($path -eq '/api/config') {
        Send-Json $ctx @{ ok = $true; folder = $script:Cfg.folder; format = $script:Cfg.format; width = $script:Cfg.width }
        return
    }
    if ($path -eq '/api/open') {
        if ($method -ne 'POST') { Send-Json $ctx @{ ok = $false; error = 'method not allowed' } 405; return }
        Handle-Open $ctx; return
    }
    if ($path -eq '/api/export-one') { Handle-ExportOne $ctx; return }
    if ($path -eq '/api/select-folder') { Handle-SelectFolder $ctx; return }
    if ($path -eq '/api/open-folder') { Handle-OpenFolder $ctx; return }
    if ($path -eq '/api/save-config') { Handle-SaveConfig $ctx; return }
    if ($path -eq '/api/quit') { Send-Json $ctx @{ ok = $true }; $script:ShouldExit = $true; return }

    if ($path -match '^/thumbs/(\d+)$') {
        $n = [int]$Matches[1]
        if ($script:ThumbFiles.ContainsKey($n)) { Send-File $ctx $script:ThumbFiles[$n] 'image/jpeg' 'private, max-age=3600' }
        else { Send-Json $ctx @{ ok = $false; error = '缩略图不存在' } 404 }
        return
    }
    Send-Json $ctx @{ ok = $false; error = 'not found' } 404
}

# ============================================================
# 浏览器 & 单实例检测
# ============================================================
function Open-Browser([string]$url) {
    $cands = @(
        (Join-Path $env:ProgramFiles 'Google\Chrome\Application\chrome.exe'),
        (Join-Path ${env:ProgramFiles(x86)} 'Google\Chrome\Application\chrome.exe'),
        (Join-Path ${env:ProgramFiles(x86)} 'Microsoft\Edge\Application\msedge.exe'),
        (Join-Path $env:ProgramFiles 'Microsoft\Edge\Application\msedge.exe')
    )
    foreach ($b in $cands) {
        if ($b -and (Test-Path -LiteralPath $b)) {
            try { Start-Process -FilePath $b -ArgumentList @("--app=$url", '--window-size=1500,960'); return } catch { }
        }
    }
    try { Start-Process $url } catch { Write-Log ('Open browser failed: ' + $_.Exception.Message) }
}

function Test-ExistingInstance {
    try {
        if (-not (Test-Path -LiteralPath $script:SessionFile)) { return $null }
        $s = Get-Content -LiteralPath $script:SessionFile -Raw -Encoding UTF8 | ConvertFrom-Json
        $proc = Get-Process -Id ([int]$s.pid) -ErrorAction SilentlyContinue
        if (-not $proc) { return $null }
        $r = Invoke-RestMethod -Uri ("http://127.0.0.1:{0}/api/ping" -f $s.port) -Headers @{ 'X-Token' = [string]$s.token } -TimeoutSec 3
        if ($r.ok) { return ("http://127.0.0.1:{0}/?t={1}" -f $s.port, $s.token) }
    } catch { }
    return $null
}

# ============================================================
# 主流程
# ============================================================
try {
    if (-not (Test-Path -LiteralPath $script:DataDir)) { New-Item -ItemType Directory -Path $script:DataDir -Force | Out-Null }
    Load-Config

    $existing = Test-ExistingInstance
    if ($existing) {
        Write-Log 'existing instance found, reopen browser only'
        Open-Browser $existing
        return
    }

    $cand = @()
    if ($env:PPT_EXPORTER_PORT) { $cand = @([int]$env:PPT_EXPORTER_PORT) }
    else { 8765..8785 | ForEach-Object { $cand += $_ } }

    $listener = $null
    foreach ($p in $cand) {
        try {
            $l = New-Object System.Net.HttpListener
            $l.Prefixes.Add(("http://127.0.0.1:{0}/" -f $p))
            $l.Start()
            $listener = $l
            $script:Port = $p
            break
        } catch { try { if ($l) { $l.Close() } } catch { } }
    }
    if ($null -eq $listener) { throw '无法启动本地服务：端口被占用' }
    $script:Listener = $listener

    $rb = New-Object byte[] 16
    [System.Security.Cryptography.RandomNumberGenerator]::Create().GetBytes($rb)
    $script:Token = ([BitConverter]::ToString($rb) -replace '-', '')
    $url = "http://127.0.0.1:$($script:Port)/?t=$($script:Token)"

    $session = @{ pid = $PID; port = $script:Port; token = $script:Token; started = (Get-Date).ToString('s') } | ConvertTo-Json -Compress
    [IO.File]::WriteAllText($script:SessionFile, $session, (New-Object System.Text.UTF8Encoding $false))
    Write-Log ("started pid=$PID port=$($script:Port)")

    if (-not $env:PPT_EXPORTER_NO_BROWSER) { Open-Browser $url }

    $sw = [Diagnostics.Stopwatch]::StartNew()
    $ar = $listener.BeginGetContext($null, $null)
    while (-not $script:ShouldExit) {
        if ($ar.AsyncWaitHandle.WaitOne(15000)) {
            $ctx = $listener.EndGetContext($ar)
            if ($script:ShouldExit) { try { $ctx.Response.Close() } catch { }; break }
            $ar = $listener.BeginGetContext($null, $null)
            try { Handle-Request $ctx }
            catch {
                Write-Log ('ERR ' + $_.Exception.Message + ' @line ' + $_.InvocationInfo.ScriptLineNumber)
                try { Send-Json $ctx @{ ok = $false; error = ('服务内部错误：' + $_.Exception.Message) } 500 } catch { }
            }
            finally { try { $ctx.Response.Close() } catch { } }
        } elseif (((Get-Date) - $script:LastActive).TotalMinutes -gt 15) {
            Write-Log 'idle timeout, exit'
            break
        }
    }
}
catch {
    Write-Log ('FATAL ' + ($_ | Out-String))
    if (-not $env:PPT_EXPORTER_NO_BROWSER) { Show-Fatal ('PPT 单页导出器启动失败：' + $_.Exception.Message) }
}
finally {
    try { Close-Presentation } catch { }
    # 只有 PowerPoint 进程是自己新建的才退出它；接入用户已有实例时只释放引用，不关用户的窗口
    Reset-PptApp
    try { if ($script:Listener) { $script:Listener.Stop(); $script:Listener.Close() } } catch { }
    Start-Sleep -Milliseconds 400
    try { if (Test-Path -LiteralPath $script:ThumbDir) { Remove-Item -LiteralPath $script:ThumbDir -Recurse -Force -ErrorAction SilentlyContinue } } catch { }
    try { if (Test-Path -LiteralPath $script:SourceDir) { Remove-Item -LiteralPath $script:SourceDir -Recurse -Force -ErrorAction SilentlyContinue } } catch { }
    try { if (Test-Path -LiteralPath $script:SessionFile) { Remove-Item -LiteralPath $script:SessionFile -Force -ErrorAction SilentlyContinue } } catch { }
    Write-Log 'exit'
}