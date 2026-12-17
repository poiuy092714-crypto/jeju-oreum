# Local test server for AI recommendation (runs only on this PC, http://localhost:8765/)
#  - serves the app files
#  - /config.js is generated here (mode proxy -> /recommend), so the committed config.js stays 'off'
#  - POST /recommend: puts the request into dev-test/mailbox and waits for the answer file
#    (a sub-agent plays the AI: it reads mailbox/req-*.json and writes mailbox/res-*.json)
param([int]$Port = 8765, [int]$WaitSeconds = 150)

$ErrorActionPreference = 'Stop'
$here = Split-Path -Parent $MyInvocation.MyCommand.Path
$root = (Resolve-Path (Join-Path $here '..')).Path
$mail = Join-Path $here 'mailbox'
New-Item -ItemType Directory -Force $mail | Out-Null
Get-ChildItem $mail -File -ErrorAction SilentlyContinue | Remove-Item -Force

$utf8 = New-Object System.Text.UTF8Encoding($false)
$types = @{ '.html'='text/html; charset=utf-8'; '.js'='text/javascript; charset=utf-8'; '.json'='application/json; charset=utf-8'; '.md'='text/plain; charset=utf-8'; '.css'='text/css; charset=utf-8'; '.svg'='image/svg+xml'; '.png'='image/png'; '.jpg'='image/jpeg'; '.webp'='image/webp' }

$listener = New-Object System.Net.HttpListener
$listener.Prefixes.Add("http://localhost:$Port/")
$listener.Start()
Write-Host "TEST SERVER READY http://localhost:$Port/"

function Send($ctx, [int]$code, [string]$type, [byte[]]$bytes) {
  $ctx.Response.StatusCode = $code
  $ctx.Response.ContentType = $type
  $ctx.Response.Headers.Add('Cache-Control', 'no-store')
  $ctx.Response.ContentLength64 = $bytes.Length
  $ctx.Response.OutputStream.Write($bytes, 0, $bytes.Length)
  $ctx.Response.OutputStream.Close()
}
function SendText($ctx, [int]$code, [string]$type, [string]$text) { Send $ctx $code $type ($utf8.GetBytes($text)) }

while ($listener.IsListening) {
  $ctx = $listener.GetContext()
  try {
    $req = $ctx.Request
    $path = [Uri]::UnescapeDataString($req.Url.AbsolutePath)
    if ($req.HttpMethod -eq 'POST' -and $path -eq '/recommend') {
      $reader = New-Object System.IO.StreamReader($req.InputStream, $utf8)
      $body = $reader.ReadToEnd()
      $id = [Guid]::NewGuid().ToString('N').Substring(0, 8)
      $reqFile = Join-Path $mail "req-$id.json"
      $resFile = Join-Path $mail "res-$id.json"
      [IO.File]::WriteAllText($reqFile, $body, $utf8)
      Write-Host ("[{0}] request {1} received, waiting for the AI sub-agent..." -f (Get-Date -Format HH:mm:ss), $id)
      $deadline = (Get-Date).AddSeconds($WaitSeconds)
      while (-not (Test-Path $resFile) -and (Get-Date) -lt $deadline) { Start-Sleep -Milliseconds 300 }
      if (Test-Path $resFile) {
        Start-Sleep -Milliseconds 200
        $answer = [IO.File]::ReadAllText($resFile, $utf8)
        try { $null = $answer | ConvertFrom-Json; SendText $ctx 200 'application/json; charset=utf-8' $answer; Write-Host "[$id] answered" }
        catch { SendText $ctx 502 'application/json; charset=utf-8' '{"error":"bad json from sub-agent"}'; Write-Host "[$id] bad JSON" }
      } else {
        SendText $ctx 504 'application/json; charset=utf-8' '{"error":"no answer in time"}'
        Write-Host "[$id] timeout"
      }
      Remove-Item $reqFile, $resFile -Force -ErrorAction SilentlyContinue
      continue
    }
    if ($req.HttpMethod -ne 'GET') { SendText $ctx 405 'text/plain; charset=utf-8' 'method not allowed'; continue }
    if ($path -eq '/config.js') {
      $cfg = "window.AI_CONFIG = { mode: 'proxy', endpoint: '/recommend', systemPromptPath: 'prompts/system-prompt.md', timeoutMs: $(($WaitSeconds + 20) * 1000), maxCandidates: 23 };"
      SendText $ctx 200 $types['.js'] $cfg; continue
    }
    if ($path -eq '/') { $path = '/index.html' }
    $full = [IO.Path]::GetFullPath((Join-Path $root $path.TrimStart('/')))
    $rel = $full.Substring([Math]::Min($root.Length, $full.Length))
    $ext = [IO.Path]::GetExtension($full).ToLower()
    $blocked = (-not $full.StartsWith($root)) -or $rel -match '\\(\.git|dev-test|\.claude)(\\|$)' -or (-not $types.ContainsKey($ext))
    if ($blocked -or -not (Test-Path $full -PathType Leaf)) { SendText $ctx 404 'text/plain; charset=utf-8' 'not found'; continue }
    Send $ctx 200 $types[$ext] ([IO.File]::ReadAllBytes($full))
  } catch {
    Write-Host ("error: " + $_.Exception.Message)
    try { $ctx.Response.Abort() } catch {}
  }
}
