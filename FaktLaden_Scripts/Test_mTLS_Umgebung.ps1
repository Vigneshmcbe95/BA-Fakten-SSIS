where.exe sqlplus
Get-OdbcDriver | Where-Object Name -like "*Oracle*" | Select-Object Name, Platform
Test-NetConnection l9800022db.dst.baintern.de -Port 57577
Test-NetConnection l9801022db.dst.baintern.de -Port 57577
