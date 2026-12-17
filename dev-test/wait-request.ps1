# Blocks until a request file without an answer exists (max N seconds), then prints its path.
# Prints NONE when nothing came, STOP when dev-test/mailbox/STOP exists.
param([int]$Seconds = 100)
$mail = Join-Path (Split-Path -Parent $MyInvocation.MyCommand.Path) 'mailbox'
$end = (Get-Date).AddSeconds($Seconds)
while ((Get-Date) -lt $end) {
  if (Test-Path (Join-Path $mail 'STOP')) { 'STOP'; exit 0 }
  $r = Get-ChildItem $mail -Filter 'req-*.json' -ErrorAction SilentlyContinue | Sort-Object LastWriteTime | Where-Object { -not (Test-Path (Join-Path $mail ($_.Name -replace '^req-', 'res-'))) } | Select-Object -First 1
  if ($r) { Start-Sleep -Milliseconds 200; $r.FullName; exit 0 }
  Start-Sleep -Milliseconds 400
}
'NONE'
