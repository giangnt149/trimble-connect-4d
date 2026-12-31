param(
  [int]$Port = 8080
)

$Root = $PSScriptRoot
$Prefix = "http://localhost:$Port/"

$Listener = New-Object System.Net.HttpListener
$Listener.Prefixes.Add($Prefix)
$Listener.Start()

Write-Host "==================================================" -ForegroundColor Cyan
Write-Host " Trimble Connect 4D Extension Server (CORS Enabled)" -ForegroundColor Cyan
Write-Host " URL  : $Prefix" -ForegroundColor Green
Write-Host " Root : $Root"
Write-Host " Nhấn Ctrl+C để dừng server."
Write-Host "==================================================" -ForegroundColor Cyan

$MimeTypes = @{
  ".html" = "text/html; charset=utf-8"
  ".js"   = "application/javascript; charset=utf-8"
  ".css"  = "text/css; charset=utf-8"
  ".json" = "application/json; charset=utf-8"
  ".svg"  = "image/svg+xml"
  ".csv"  = "text/csv; charset=utf-8"
  ".png"  = "image/png"
  ".ico"  = "image/x-icon"
}

try {
  while ($Listener.IsListening) {
    $Context = $Listener.GetContext()
    $Request = $Context.Request
    $Response = $Context.Response

    # Bật CORS bắt buộc cho Trimble Connect Extension
    $Response.Headers.Add("Access-Control-Allow-Origin", "*")
    $Response.Headers.Add("Access-Control-Allow-Methods", "GET, OPTIONS")
    $Response.Headers.Add("Access-Control-Allow-Headers", "*")

    if ($Request.HttpMethod -eq "OPTIONS") {
      $Response.StatusCode = 204
      $Response.Close()
      continue
    }

    $RelPath = $Request.Url.AbsolutePath.TrimStart("/")
    if ([string]::IsNullOrWhiteSpace($RelPath)) { $RelPath = "index.html" }

    $SafePath = Join-Path $Root ($RelPath -replace "/", "\")
    if ((Test-Path $SafePath) -and -not (Get-Item $SafePath).PSIsContainer) {
      $Ext = [System.IO.Path]::GetExtension($SafePath).ToLower()
      $Response.ContentType = if ($MimeTypes.ContainsKey($Ext)) { $MimeTypes[$Ext] } else { "application/octet-stream" }
      $Bytes = [System.IO.File]::ReadAllBytes($SafePath)
      $Response.ContentLength64 = $Bytes.Length
      $Response.OutputStream.Write($Bytes, 0, $Bytes.Length)
    } else {
      $Response.StatusCode = 404
      $Msg = [System.Text.Encoding]::UTF8.GetBytes("404 Not Found: $RelPath")
      $Response.OutputStream.Write($Msg, 0, $Msg.Length)
    }
    $Response.Close()
  }
} finally {
  $Listener.Stop()
}
