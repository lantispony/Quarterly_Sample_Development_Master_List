# Minimal static file server (TcpListener, no admin rights needed) for local verification.
# GET  /<path>            -> serve file from $Root
# POST /__save/<name>     -> write request body into $Root\__out\<name>
$ErrorActionPreference = 'Stop'
$Root = 'D:\AI\Quarterly_Sample_Development_Master_List'
$Port = 8123
$OutDir = Join-Path $Root '__out'
if (-not (Test-Path $OutDir)) { New-Item -ItemType Directory -Force $OutDir | Out-Null }

$listener = New-Object System.Net.Sockets.TcpListener([System.Net.IPAddress]::Loopback, $Port)
$listener.Start()
Write-Output "LISTENING http://127.0.0.1:$Port/  root=$Root"

function Get-ContentType([string]$p) {
  switch -Regex ($p) {
    '\.html?$' { 'text/html; charset=utf-8'; break }
    '\.pdf$'   { 'application/pdf'; break }
    '\.json$'  { 'application/json; charset=utf-8'; break }
    '\.xlsx$'  { 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'; break }
    '\.png$'   { 'image/png'; break }
    default    { 'application/octet-stream' }
  }
}

while ($true) {
  $client = $listener.AcceptTcpClient()
  try {
    $stream = $client.GetStream()
    $stream.ReadTimeout = 15000
    # --- read header block byte by byte until CRLFCRLF ---
    $hb = New-Object System.Collections.Generic.List[byte]
    $prev = 0; $count = 0
    while ($true) {
      $b = $stream.ReadByte()
      if ($b -lt 0) { break }
      $hb.Add([byte]$b)
      if ($hb.Count -ge 4) {
        $n = $hb.Count
        if ($hb[$n-4] -eq 13 -and $hb[$n-3] -eq 10 -and $hb[$n-2] -eq 13 -and $hb[$n-1] -eq 10) { break }
      }
    }
    if ($hb.Count -eq 0) { $client.Close(); continue }
    $header = [System.Text.Encoding]::ASCII.GetString($hb.ToArray())
    $lines = $header -split "`r`n"
    $parts = $lines[0] -split ' '
    $method = $parts[0]; $rawUrl = $parts[1]
    $path = [uri]::UnescapeDataString(($rawUrl -split '\?')[0])

    if ($method -eq 'POST' -and $path -like '/__save/*') {
      $len = 0
      foreach ($l in $lines) { if ($l -match '^(?i)Content-Length:\s*(\d+)') { $len = [int]$Matches[1] } }
      $body = New-Object byte[] $len
      $read = 0
      while ($read -lt $len) {
        $r = $stream.Read($body, $read, $len - $read)
        if ($r -le 0) { break }
        $read += $r
      }
      $name = Split-Path $path -Leaf
      $target = Join-Path $OutDir $name
      [System.IO.File]::WriteAllBytes($target, $body)
      Write-Output "SAVED $target ($read bytes)"
      $msg = [System.Text.Encoding]::UTF8.GetBytes("saved $read")
      $head = [System.Text.Encoding]::ASCII.GetBytes("HTTP/1.1 200 OK`r`nAccess-Control-Allow-Origin: *`r`nContent-Type: text/plain`r`nContent-Length: $($msg.Length)`r`nConnection: close`r`n`r`n")
      $stream.Write($head,0,$head.Length); $stream.Write($msg,0,$msg.Length)
    }
    else {
      if ($path -eq '/') { $path = '/index.html' }
      $file = Join-Path $Root ($path.TrimStart('/') -replace '/','\')
      if (Test-Path $file -PathType Leaf) {
        $bytes = [System.IO.File]::ReadAllBytes($file)
        $ct = Get-ContentType $file
        $head = [System.Text.Encoding]::ASCII.GetBytes("HTTP/1.1 200 OK`r`nContent-Type: $ct`r`nContent-Length: $($bytes.Length)`r`nCache-Control: no-store`r`nConnection: close`r`n`r`n")
        $stream.Write($head,0,$head.Length); $stream.Write($bytes,0,$bytes.Length)
        Write-Output "200 $path ($($bytes.Length))"
      } else {
        $msg = [System.Text.Encoding]::UTF8.GetBytes('not found')
        $head = [System.Text.Encoding]::ASCII.GetBytes("HTTP/1.1 404 Not Found`r`nContent-Type: text/plain`r`nContent-Length: $($msg.Length)`r`nConnection: close`r`n`r`n")
        $stream.Write($head,0,$head.Length); $stream.Write($msg,0,$msg.Length)
        Write-Output "404 $path"
      }
    }
    $stream.Flush()
  } catch {
    Write-Output "ERR $($_.Exception.Message)"
  } finally {
    $client.Close()
  }
}
