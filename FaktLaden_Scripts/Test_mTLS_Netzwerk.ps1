$hosts = 'l9800022db.dst.baintern.de', 'l9801022db.dst.baintern.de'
$ips = foreach ($h in $hosts) { (Resolve-DnsName $h -Type A).IPAddress }
$ips | ForEach-Object { Write-Host "Oracle-IP: $_" }

$ende = (Get-Date).AddSeconds(150)
while ((Get-Date) -lt $ende) {
    Write-Host "----- $(Get-Date -Format 'HH:mm:ss') -----"
    Get-NetTCPConnection -ErrorAction SilentlyContinue |
        Where-Object { $ips -contains $_.RemoteAddress -or $_.RemotePort -eq 57577 -or $_.State -eq 'SynSent' } |
        Select-Object LocalPort, RemoteAddress, RemotePort, State, OwningProcess,
            @{ n = 'Prozess'; e = { (Get-Process -Id $_.OwningProcess -ErrorAction SilentlyContinue).ProcessName } } |
        Format-Table -AutoSize
    Start-Sleep -Seconds 5
}
