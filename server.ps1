# Lightweight zero-install local web server & Vertex AI proxy for Formulir Kebutuhan Tamu
# Uses pure .NET TcpListener on 127.0.0.1 — works on standard non-admin Windows PCs with zero installs.

param(
  [int]$Port = 8765,
  [switch]$NoBrowser
)

$ErrorActionPreference = 'Stop'
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12

$rootDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$url = "http://127.0.0.1:$Port/"

$listener = New-Object System.Net.Sockets.TcpListener([System.Net.IPAddress]::Loopback, $Port)
$listener.Start()

Write-Host "==========================================================" -ForegroundColor Cyan
Write-Host "  Formulir Kebutuhan Tamu - AI Scanner & Rekap Excel" -ForegroundColor White
Write-Host "  Server aktif di: $url" -ForegroundColor Green
Write-Host "  Biarkan jendela ini terbuka selama memakai aplikasi." -ForegroundColor Yellow
Write-Host "  Tekan Ctrl+C atau tutup jendela ini untuk berhenti." -ForegroundColor Gray
Write-Host "==========================================================" -ForegroundColor Cyan

if (-not $NoBrowser) {
  Start-Process $url
}

$mimeMap = @{
  '.html' = 'text/html; charset=utf-8'
  '.css'  = 'text/css; charset=utf-8'
  '.js'   = 'application/javascript; charset=utf-8'
  '.json' = 'application/json; charset=utf-8'
  '.png'  = 'image/png'
  '.jpg'  = 'image/jpeg'
  '.jpeg' = 'image/jpeg'
  '.svg'  = 'image/svg+xml'
  '.ico'  = 'image/x-icon'
}

function Send-HttpResponse($stream, [int]$statusCode, [string]$statusText, [string]$contentType, [byte[]]$bodyBytes) {
  $header = "HTTP/1.1 $statusCode $statusText`r`n" +
            "Content-Type: $contentType`r`n" +
            "Content-Length: $($bodyBytes.Length)`r`n" +
            "Connection: close`r`n" +
            "Cache-Control: no-cache`r`n`r`n"
  $headerBytes = [System.Text.Encoding]::ASCII.GetBytes($header)
  $stream.Write($headerBytes, 0, $headerBytes.Length)
  if ($bodyBytes.Length -gt 0) {
    $stream.Write($bodyBytes, 0, $bodyBytes.Length)
  }
  $stream.Flush()
}

function Read-ExactBytes($stream, [int]$count) {
  $buf = New-Object byte[] $count
  $offset = 0
  while ($offset -lt $count) {
    $read = $stream.Read($buf, $offset, $count - $offset)
    if ($read -le 0) { break }
    $offset += $read
  }
  return $buf
}

function Read-HttpRequest($stream) {
  $ms = New-Object System.IO.MemoryStream
  $one = New-Object byte[] 1
  $matched = 0
  # Read headers byte-by-byte until \r\n\r\n
  while ($true) {
    $r = $stream.Read($one, 0, 1)
    if ($r -le 0) { return $null }
    $ms.WriteByte($one[0])
    $b = $one[0]
    if (($matched -eq 0 -and $b -eq 13) -or
        ($matched -eq 1 -and $b -eq 10) -or
        ($matched -eq 2 -and $b -eq 13) -or
        ($matched -eq 3 -and $b -eq 10)) {
      $matched++
      if ($matched -eq 4) { break }
    } elseif ($b -eq 13) {
      $matched = 1
    } else {
      $matched = 0
    }
    if ($ms.Length -gt 65536) { return $null }
  }

  $headerText = [System.Text.Encoding]::ASCII.GetString($ms.ToArray())
  $ms.Dispose()
  $lines = $headerText -split "`r`n"
  if ($lines.Length -lt 1) { return $null }

  $reqLine = $lines[0].Trim() -split '\s+'
  if ($reqLine.Length -lt 2) { return $null }

  $headers = @{}
  for ($i = 1; $i -lt $lines.Length; $i++) {
    $line = $lines[$i]
    $colon = $line.IndexOf(':')
    if ($colon -gt 0) {
      $k = $line.Substring(0, $colon).Trim().ToLowerInvariant()
      $v = $line.Substring($colon + 1).Trim()
      $headers[$k] = $v
    }
  }

  $contentLength = 0
  if ($headers.ContainsKey('content-length')) {
    [int]::TryParse($headers['content-length'], [ref]$contentLength) | Out-Null
  }

  $body = New-Object byte[] 0
  if ($contentLength -gt 0) {
    $body = Read-ExactBytes $stream $contentLength
  }

  $rawPath = $reqLine[1]
  $qIdx = $rawPath.IndexOf('?')
  $cleanPath = if ($qIdx -ge 0) { $rawPath.Substring(0, $qIdx) } else { $rawPath }

  return @{
    Method  = $reqLine[0].ToUpperInvariant()
    Path    = [System.Uri]::UnescapeDataString($cleanPath)
    Headers = $headers
    Body    = $body
  }
}

try {
  while ($true) {
    $client = $listener.AcceptTcpClient()
    $client.ReceiveTimeout = 30000
    $client.SendTimeout = 120000
    try {
      $stream = $client.GetStream()
      $req = Read-HttpRequest $stream
      if (-not $req) { continue }

      $path = $req.Path

      if ($req.Method -eq 'POST' -and $path -eq '/api/gemini-proxy') {
        $targetUrl = [string]$req.Headers['x-target-url']
        if ($targetUrl -notmatch '^https://(aiplatform|generativelanguage)\.googleapis\.com/') {
          $errBytes = [System.Text.Encoding]::UTF8.GetBytes('{"error":{"message":"Endpoint tidak diizinkan."}}')
          Send-HttpResponse $stream 403 'Forbidden' 'application/json; charset=utf-8' $errBytes
          continue
        }

        $webReq = [System.Net.HttpWebRequest]::Create($targetUrl)
        $webReq.Method = 'POST'
        $webReq.ContentType = 'application/json; charset=utf-8'
        $webReq.Timeout = 120000
        $webReq.ContentLength = $req.Body.Length

        $reqStream = $webReq.GetRequestStream()
        $reqStream.Write($req.Body, 0, $req.Body.Length)
        $reqStream.Close()

        try {
          $webRes = $webReq.GetResponse()
          $resReader = New-Object System.IO.StreamReader($webRes.GetResponseStream(), [System.Text.Encoding]::UTF8)
          $respText = $resReader.ReadToEnd()
          $resReader.Close()
          $webRes.Close()
          Send-HttpResponse $stream 200 'OK' 'application/json; charset=utf-8' ([System.Text.Encoding]::UTF8.GetBytes($respText))
        } catch [System.Net.WebException] {
          $statusCode = 502
          $respText = '{"error":{"message":"Gagal menghubungi server Google AI."}}'
          if ($_.Exception.Response) {
            $errRes = $_.Exception.Response
            $statusCode = [int]$errRes.StatusCode
            $errReader = New-Object System.IO.StreamReader($errRes.GetResponseStream(), [System.Text.Encoding]::UTF8)
            $respText = $errReader.ReadToEnd()
            $errReader.Close()
          } else {
            $msg = $_.Exception.Message -replace '"', '\"'
            $respText = '{"error":{"message":"' + $msg + '"}}'
          }
          Send-HttpResponse $stream $statusCode 'Error' 'application/json; charset=utf-8' ([System.Text.Encoding]::UTF8.GetBytes($respText))
        }
        continue
      }

      # Static file serving
      if ($path -eq '/' -or [string]::IsNullOrEmpty($path)) {
        $relPath = 'index.html'
      } else {
        $relPath = $path.TrimStart('/') -replace '/', '\'
      }

      $fullPath = [System.IO.Path]::GetFullPath((Join-Path $rootDir $relPath))
      if (-not $fullPath.StartsWith($rootDir, [System.StringComparison]::OrdinalIgnoreCase) -or -not (Test-Path $fullPath -PathType Leaf)) {
        Send-HttpResponse $stream 404 'Not Found' 'text/plain; charset=utf-8' ([System.Text.Encoding]::UTF8.GetBytes('Not Found'))
        continue
      }

      $ext = [System.IO.Path]::GetExtension($fullPath).ToLowerInvariant()
      $ctype = if ($mimeMap.ContainsKey($ext)) { $mimeMap[$ext] } else { 'application/octet-stream' }
      $fileBytes = [System.IO.File]::ReadAllBytes($fullPath)
      Send-HttpResponse $stream 200 'OK' $ctype $fileBytes
    } catch {
      try {
        $msg = $_.Exception.Message -replace '"', '\"'
        $errBytes = [System.Text.Encoding]::UTF8.GetBytes('{"error":{"message":"Server lokal error: ' + $msg + '"}}')
        Send-HttpResponse $stream 500 'Internal Server Error' 'application/json; charset=utf-8' $errBytes
      } catch {}
    } finally {
      $client.Close()
    }
  }
} finally {
  $listener.Stop()
}
