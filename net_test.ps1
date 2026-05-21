Write-Host "=== Test 1: data.ekape.or.kr ping ==="
Test-Connection -ComputerName "data.ekape.or.kr" -Count 2 -ErrorAction SilentlyContinue | Format-Table Address, ResponseTime
Write-Host ""
Write-Host "=== Test 2: HTTPS port 443 ==="
try {
    $tcp = New-Object System.Net.Sockets.TcpClient
    $result = $tcp.BeginConnect("data.ekape.or.kr", 443, $null, $null)
    $wait = $result.AsyncWaitHandle.WaitOne(5000, $false)
    if ($wait) { Write-Host "Port 443: OPEN" } else { Write-Host "Port 443: BLOCKED/TIMEOUT" }
    $tcp.Close()
} catch { Write-Host "Port 443: $($_.Exception.Message)" }

Write-Host ""
Write-Host "=== Test 3: HTTP port 80 ==="
try {
    $r = Invoke-WebRequest -Uri "http://data.ekape.or.kr" -TimeoutSec 10 -UseBasicParsing -MaximumRedirection 0 -ErrorAction Stop
    Write-Host "HTTP: OK (Status $($r.StatusCode))"
} catch {
    if ($_.Exception.Response) { Write-Host "HTTP: Response $($_.Exception.Response.StatusCode)" }
    else { Write-Host "HTTP: $($_.Exception.Message)" }
}
