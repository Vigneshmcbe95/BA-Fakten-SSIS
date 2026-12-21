New-Item -ItemType Directory -Force E:\Temp | Out-Null
pktmon filter add -p 57577
pktmon start --capture -f E:\Temp\mtls.etl
Read-Host "Jetzt Test_mTLS_Variante_A.sql in SSMS ausführen, Fehler abwarten, dann Enter drücken"
pktmon stop
pktmon format E:\Temp\mtls.etl -o E:\Temp\mtls.txt
pktmon filter remove
Remove-Item E:\Temp\mtls.etl
notepad E:\Temp\mtls.txt
