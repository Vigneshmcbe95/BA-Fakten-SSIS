$hosts = 'l9800022db.dst.baintern.de', 'l9801022db.dst.baintern.de'
$ips = foreach ($h in $hosts) { (Resolve-DnsName $h -Type A).IPAddress }
$ips | ForEach-Object { Write-Host "Oracle-IP: $_" }
Write-Host "Rechner: $(hostname)"
Write-Host ">>> JETZT in SSMS Test_mTLS_Variante_A.sql mit F5 starten <<<" -ForegroundColor Yellow

$ende = (Get-Date).AddSeconds(300)
while ((Get-Date) -lt $ende) {
    $treffer = Get-NetTCPConnection -ErrorAction SilentlyContinue |
        Where-Object { $ips -contains $_.RemoteAddress -or $_.RemotePort -eq 57577 -or $_.State -eq 'SynSent' }
    if ($treffer) {
        Write-Host "----- $(Get-Date -Format 'HH:mm:ss') -----" -ForegroundColor Green
        $treffer | Select-Object LocalPort, RemoteAddress, RemotePort, State, OwningProcess,
            @{ n = 'Prozess'; e = { (Get-Process -Id $_.OwningProcess -ErrorAction SilentlyContinue).ProcessName } } |
            Format-Table -AutoSize
    } else {
        Write-Host "$(Get-Date -Format 'HH:mm:ss') keine Verbindung"
    }
    Start-Sleep -Seconds 2
}
