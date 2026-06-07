# Portable Cowork - local static file server (no install, no exe).
# Right-click -> "Run with PowerShell", or:
#   powershell -ExecutionPolicy Bypass -File "Start (Windows).ps1"
$ErrorActionPreference = 'Stop'

$root = Split-Path -Parent $MyInvocation.MyCommand.Path
$webDir = Join-Path $root 'web'
$configPath = Join-Path $webDir 'config.json'

$port = 5500
if (Test-Path $configPath) {
  try {
    $cfg = Get-Content $configPath -Raw | ConvertFrom-Json
    if ($cfg.app.port) { $port = [int]$cfg.app.port }
  } catch { }
}

$prefix = "http://localhost:$port/"
$listener = New-Object System.Net.HttpListener
$listener.Prefixes.Add($prefix)
try {
  $listener.Start()
} catch {
  Write-Host "ERROR: could not start the server on $prefix." -ForegroundColor Red
  Write-Host "Port $port may already be in use, or the host is not a loopback address." -ForegroundColor Red
  Write-Host "Close whatever is using the port, or change 'app.port' in web/config.json (and update the Azure redirect URI to match)." -ForegroundColor Red
  exit 1
}
Write-Host "Portable Cowork serving '$webDir' at $prefix  (Ctrl+C to stop)"
Start-Process $prefix

$mime = @{
  '.html' = 'text/html; charset=utf-8'
  '.js'   = 'text/javascript; charset=utf-8'
  '.css'  = 'text/css; charset=utf-8'
  '.json' = 'application/json; charset=utf-8'
  '.svg'  = 'image/svg+xml'
  '.ico'  = 'image/x-icon'
  '.png'  = 'image/png'
  '.map'  = 'application/json'
  '.txt'  = 'text/plain; charset=utf-8'
}

$rootFull = [System.IO.Path]::GetFullPath($webDir) + [System.IO.Path]::DirectorySeparatorChar

try {
  while ($listener.IsListening) {
    $ctx = $listener.GetContext()
    # Per-request try/catch so one bad request can't kill the server.
    try {
      $rel = [System.Uri]::UnescapeDataString($ctx.Request.Url.AbsolutePath).TrimStart('/')
      if ([string]::IsNullOrWhiteSpace($rel)) { $rel = 'index.html' }
      $path = Join-Path $webDir $rel

      # Path-traversal guard: resolve the full path and require it stays inside web/.
      # Neutralizes percent-encoded '..' (e.g. /..%2f..%2fconfig.json) that survives URL
      # normalization and is only decoded by UnescapeDataString above.
      $full = [System.IO.Path]::GetFullPath($path)

      if (-not $full.StartsWith($rootFull, [System.StringComparison]::OrdinalIgnoreCase)) {
        $ctx.Response.StatusCode = 403
        $msg = [System.Text.Encoding]::UTF8.GetBytes('403 Forbidden')
        $ctx.Response.OutputStream.Write($msg, 0, $msg.Length)
      } elseif ((Test-Path $full) -and -not (Get-Item $full).PSIsContainer) {
        $ext = [System.IO.Path]::GetExtension($full).ToLower()
        $ct = $mime[$ext]; if (-not $ct) { $ct = 'application/octet-stream' }
        $bytes = [System.IO.File]::ReadAllBytes($full)
        $ctx.Response.ContentType = $ct
        $ctx.Response.ContentLength64 = $bytes.Length
        $ctx.Response.OutputStream.Write($bytes, 0, $bytes.Length)
      } else {
        $ctx.Response.StatusCode = 404
        $msg = [System.Text.Encoding]::UTF8.GetBytes('404 Not Found')
        $ctx.Response.OutputStream.Write($msg, 0, $msg.Length)
      }
    } catch {
      try { $ctx.Response.StatusCode = 500 } catch { }
    } finally {
      try { $ctx.Response.OutputStream.Close() } catch { }
    }
  }
} finally {
  $listener.Stop()
}
