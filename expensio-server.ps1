# Expensio 本機靜態網頁伺服器。由 Expensio.vbs 啟動，不顯示額外視窗。
$ErrorActionPreference = "Stop"
$ProgressPreference = "SilentlyContinue"

$HostAddress = "127.0.0.1"
$Port = 8000
$script:AppUrl = "http://${HostAddress}:${Port}/"

function Get-ServerPids {
    $ids = New-Object System.Collections.Generic.List[int]
    foreach ($proc in @(Get-CimInstance Win32_Process -Filter "Name = 'powershell.exe'")) {
        $procId = [int]$proc.ProcessId
        $command = [string]$proc.CommandLine
        if ($procId -ne $PID -and $command -like "*expensio-server.ps1*") {
            $ids.Add($procId)
        }
    }
    $rows = @(Get-NetTCPConnection -LocalAddress $HostAddress -LocalPort $Port -State Listen -ErrorAction SilentlyContinue)
    foreach ($row in $rows) {
        $procId = [int]$row.OwningProcess
        if ($procId -gt 4 -and $procId -ne $PID -and -not $ids.Contains($procId)) {
            $ids.Add($procId)
        }
    }
    return @($ids)
}

function Stop-ExistingServer {
    $targets = @(Get-ServerPids | Select-Object -Unique)
    if ($targets.Count -eq 0) {
        return $false
    }
    foreach ($procId in $targets) {
        Stop-Process -Id $procId -Force -ErrorAction SilentlyContinue
    }
    $deadline = (Get-Date).AddSeconds(5)
    do {
        $alive = $false
        foreach ($procId in $targets) {
            if (Get-Process -Id $procId -ErrorAction SilentlyContinue) {
                $alive = $true
            }
        }
        if (-not $alive) {
            return $true
        }
        Start-Sleep -Milliseconds 100
    } while ((Get-Date) -lt $deadline)
    throw "無法關閉已在 $script:AppUrl 執行的伺服器。"
}

function Start-FileServer {
    param(
        [System.Net.HttpListener]$Listener,
        [string]$StaticRoot,
        [hashtable]$Clients,
        [hashtable]$State
    )
    $loop = @'
param($listener, $staticRoot, $clients, $state)
$presenceScript = @"
<script>
(function () {
  var key = "expensio-server-tab";
  var id = sessionStorage.getItem(key);
  if (!id) {
    id = Date.now().toString(36) + Math.random().toString(36).slice(2);
    sessionStorage.setItem(key, id);
  }
  function ping(kind) {
    var url = "/__expensio/" + kind + "?id=" + encodeURIComponent(id);
    if (kind === "bye" && navigator.sendBeacon) {
      navigator.sendBeacon(url);
      return;
    }
    fetch(url, { cache: "no-store", keepalive: true }).catch(function () {});
  }
  ping("hello");
  setInterval(function () { ping("beat"); }, 5000);
  window.addEventListener("pagehide", function () { ping("bye"); });
})();
</script>
"@
function Update-Presence([string]$kind, [string]$id) {
    if ([string]::IsNullOrWhiteSpace($id)) { return }
    if ($kind -eq "bye") {
        [void]$clients.Remove($id)
        return
    }
    $clients[$id] = [datetime]::UtcNow
    $state.Seen = $true
}
function Get-PresenceId([string]$query) {
    if ($query.StartsWith("?")) { $query = $query.Substring(1) }
    foreach ($part in $query.Split("&")) {
        if ($part.StartsWith("id=")) {
            return [Uri]::UnescapeDataString($part.Substring(3))
        }
    }
    return ""
}
function Get-PageBytes([string]$file, [string]$absolutePath) {
    if ($absolutePath -eq "/" -or $absolutePath -eq "/index.html") {
        $html = [IO.File]::ReadAllText($file, [Text.Encoding]::UTF8)
        $marker = "</body>"
        $index = $html.LastIndexOf($marker, [StringComparison]::OrdinalIgnoreCase)
        if ($index -ge 0) {
            $html = $html.Insert($index, $presenceScript)
        } else {
            $html += $presenceScript
        }
        return [Text.Encoding]::UTF8.GetBytes($html)
    }
    return [IO.File]::ReadAllBytes($file)
}
function Get-ContentType([string]$path) {
    switch ([IO.Path]::GetExtension($path).ToLowerInvariant()) {
        ".html" { "text/html; charset=utf-8" }
        ".css"  { "text/css; charset=utf-8" }
        ".js"   { "text/javascript; charset=utf-8" }
        ".json" { "application/json; charset=utf-8" }
        ".png"  { "image/png" }
        ".jpg"  { "image/jpeg" }
        ".jpeg" { "image/jpeg" }
        ".gif"  { "image/gif" }
        ".webp" { "image/webp" }
        ".svg"  { "image/svg+xml" }
        ".ico"  { "image/x-icon" }
        ".map"  { "application/json; charset=utf-8" }
        ".woff" { "font/woff" }
        ".woff2" { "font/woff2" }
        default { "application/octet-stream" }
    }
}
function Resolve-WebFile([string]$root, [string]$absolutePath) {
    $path = [Uri]::UnescapeDataString($absolutePath)
    if ($path -eq "/" -or $path -eq "/index.html") {
        return (Join-Path $root "index.html")
    }
    if ($path.StartsWith("/static/")) {
        $path = $path.Substring(7)
    }
    $relative = ($path.TrimStart("/") -replace "/", [IO.Path]::DirectorySeparatorChar).TrimStart("\")
    if ([string]::IsNullOrWhiteSpace($relative)) { return $null }
    $base = [IO.Path]::GetFullPath($root)
    if (-not $base.EndsWith("\")) { $base += "\" }
    $full = [IO.Path]::GetFullPath((Join-Path $root $relative))
    if (-not $full.StartsWith($base, [StringComparison]::OrdinalIgnoreCase)) { return $null }
    return $full
}
while ($listener.IsListening) {
    try { $context = $listener.GetContext() } catch { break }
    $response = $context.Response
    try {
        $response.Headers["Cache-Control"] = "no-cache"
        $absolutePath = $context.Request.Url.AbsolutePath
        if ($absolutePath.StartsWith("/__expensio/")) {
            $kind = $absolutePath.Substring(12)
            Update-Presence $kind (Get-PresenceId $context.Request.Url.Query)
            $response.StatusCode = 204
            $response.ContentLength64 = 0
        } else {
        $file = Resolve-WebFile $staticRoot $absolutePath
        if ($file -and (Test-Path -LiteralPath $file -PathType Leaf)) {
            $bytes = Get-PageBytes $file $absolutePath
            $response.StatusCode = 200
            $response.ContentType = Get-ContentType $file
            $response.ContentLength64 = $bytes.LongLength
            $response.OutputStream.Write($bytes, 0, $bytes.Length)
        } else {
            $body = [Text.Encoding]::UTF8.GetBytes("Not found")
            $response.StatusCode = 404
            $response.ContentType = "text/plain; charset=utf-8"
            $response.ContentLength64 = $body.LongLength
            $response.OutputStream.Write($body, 0, $body.Length)
        }
        }
    } catch {
    } finally {
        try { $response.OutputStream.Close() } catch {}
        try { $response.Close() } catch {}
    }
}
'@
    $runspace = [runspacefactory]::CreateRunspace()
    $runspace.Open()
    $worker = [powershell]::Create()
    $worker.Runspace = $runspace
    [void]$worker.AddScript($loop).AddArgument($Listener).AddArgument($StaticRoot).AddArgument($Clients).AddArgument($State)
    $handle = $worker.BeginInvoke()
    return @{ Runspace = $runspace; Worker = $worker; Handle = $handle }
}

function Wait-ForPagesToClose {
    param(
        [System.Net.HttpListener]$Listener,
        [hashtable]$Clients,
        [hashtable]$State
    )
    if ($env:EXPENSIO_NO_BROWSER -ne "1") {
        Start-Process $script:AppUrl
    }
    $startedAt = Get-Date
    $quietSince = $null
    while ($Listener.IsListening) {
        Start-Sleep -Milliseconds 300
        $now = [datetime]::UtcNow
        foreach ($key in @($Clients.Keys)) {
            $seenAt = $Clients[$key]
            if ($seenAt -and ($now - [datetime]$seenAt).TotalSeconds -gt 180) {
                [void]$Clients.Remove($key)
            }
        }
        if (@($Clients.Keys).Count -gt 0) {
            $quietSince = $null
            continue
        }
        if (-not $State.Seen) {
            if (((Get-Date) - $startedAt).TotalSeconds -gt 45) { break }
            continue
        }
        if (-not $quietSince) { $quietSince = Get-Date }
        if (((Get-Date) - $quietSince).TotalSeconds -ge 4) { break }
    }
}

$root = Split-Path -Parent $PSCommandPath
$staticRoot = Join-Path $root "static"
$indexPath = Join-Path $staticRoot "index.html"
if (-not (Test-Path -LiteralPath $indexPath -PathType Leaf)) {
    Add-Type -AssemblyName System.Windows.Forms
    [System.Windows.Forms.MessageBox]::Show("找不到網頁檔案。請把 Expensio.vbs 放在專案資料夾裡再雙擊。", "Expensio")
    exit 1
}

$mutex = New-Object System.Threading.Mutex($false, "Local\ExpensioLauncher")
$listener = $null
$server = $null
$clients = [hashtable]::Synchronized(@{})
$state = [hashtable]::Synchronized(@{ Seen = $false })
try {
    $acquired = $false
    try {
        $acquired = $mutex.WaitOne(15000)
    } catch [System.Threading.AbandonedMutexException] {
        $acquired = $true
    }
    if (-not $acquired) {
        throw "另一個 Expensio 正在啟動，請稍後再試。"
    }
    try {
        [void](Stop-ExistingServer)
        $started = $false
        for ($attempt = 0; $attempt -lt 20 -and -not $started; $attempt++) {
            $listener = New-Object System.Net.HttpListener
            $listener.IgnoreWriteExceptions = $true
            $listener.Prefixes.Add($script:AppUrl)
            try {
                $listener.Start()
                $started = $true
            } catch {
                try { $listener.Close() } catch {}
                $listener = $null
                Start-Sleep -Milliseconds 150
            }
        }
        if (-not $started) {
            throw "無法監聽 $script:AppUrl"
        }
    } finally {
        $mutex.ReleaseMutex() | Out-Null
    }
    $server = Start-FileServer -Listener $listener -StaticRoot $staticRoot -Clients $clients -State $state
    Wait-ForPagesToClose -Listener $listener -Clients $clients -State $state
} catch {
    Add-Type -AssemblyName System.Windows.Forms -ErrorAction SilentlyContinue
    [System.Windows.Forms.MessageBox]::Show("無法啟動。$($_.Exception.Message)", "Expensio")
    exit 1
} finally {
    if ($listener) {
        try { $listener.Stop() } catch {}
        try { $listener.Close() } catch {}
    }
    if ($server) {
        try { $server.Worker.Stop() } catch {}
        try { $server.Worker.Dispose() } catch {}
        try { $server.Runspace.Close() } catch {}
    }
    $mutex.Dispose()
}
