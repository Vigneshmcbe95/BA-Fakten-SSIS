/* =====================================================================
   Test mTLS PolyBase -> Oracle (Zertifikat statt Passwort)
   Nur auf dem Testserver (q0003713), in einer Test-Datenbank ausführen.
   ISTAT TCPS laut Andreas (14.12.2026): Host l9800022db / l9801022db.dst.baintern.de, Port 57577,
   Service ISTAT. Hostname beginnt mit kleinem "L", nicht mit "1".
   BI_DM_EXPORT ist seit 14.12. IDENTIFIED EXTERNALLY (Passwort-Login geht nicht mehr).
   Wallet: E:\Wallet\BI_DM_EXPORT (cwallet.sso = Auto-Login, ewallet.p12 = mit Passwort)
   Keine Passwörter oder DN hier speichern.

   Ablauf: Schritt 0 -> Variante D -> Variante A -> (B -> C nur wenn nötig) -> Schritt 5.
   Jede Variante ist ein eigener Block: Ext-Tabelle und Data Source werden
   vorher gelöscht und neu angelegt. Ergebnis bzw. Fehlermeldung je Block notieren.

   Testprotokoll q0003713, DB msi_dm_bst_v3:
   18.12.2026 Schritt 0: SQL Server 2022 CU26, PolyBase=1, Master Key vorhanden (by server=1).
   18.12.2026 11:40:21 Variante D: SSL Handshake Failure (error:14094410 sslv3 alert handshake
              failure), ORA-12203 -> Netz/Port/DNS ok, Server verlangt Client-Zertifikat.
   18.12.2026 11:43:53 Variante A (LoginTimeout=30): Connection Dead / Network Operation Timed Out
              (HYT00) -> kein Abbruch durch Server, hängt. Nächster Versuch: LoginTimeout=120,
              dann zweiter Host l9801022db, dann Variante B. Listener-Log bei Andreas angefragt.
   18.12.2026 11:48:45 Variante A (LoginTimeout=120): gleicher Fehler (Connection Dead / Timed Out)
              -> kein Zeitproblem, Verbindung hängt. Nächster Versuch: Variante A2 (l9801022db).
              Verdacht: DataDirect-Treiber liest cwallet.sso (Oracle-Format) nicht, nur PKCS#12
              -> Variante B mit ewallet.p12, Wallet-Passwort bei Andreas anfragen.
   18.12.2026 11:54:37 Variante A2 (l9801022db): TNS-12514 listener could not resolve SERVICE_NAME
              -> TLS-Handshake MIT Client-Zertifikat erfolgreich (Listener antwortet erst danach),
              Treiber liest cwallet.sso. ISTAT läuft nur auf Knoten 1 (Knoten 2 = Failover).
              Verdacht .sso widerlegt, Variante B nicht nötig.
   18.12.2026 Geprüft: Instanz q0003713\abnahme21 (16.0.4265.3), Wallet-Dateien vom 09.12. vorhanden.
   Offen: Knoten 1 hängt nach dem Handshake (Redirect auf gesperrten Port oder Login).
   -> Abschnitt 7 (Netzwerk-Diagnose während Variante A), danach ggf. Listener-Log bei Andreas.
   ===================================================================== */

-- =====================================================================
-- 0) Version prüfen (PolyBase-Oracle-Treiber hängt am CU)
-- =====================================================================
SELECT @@VERSION AS SqlVersion, SERVERPROPERTY('ProductUpdateLevel') AS CU;
SELECT SERVERPROPERTY('IsPolyBaseInstalled') AS PolyBase;
-- Master Key muss vorhanden sein (sonst kein CREATE DATABASE SCOPED CREDENTIAL)
SELECT name, is_master_key_encrypted_by_server FROM sys.databases WHERE name = DB_NAME();
SELECT COUNT(*) AS MasterKeyVorhanden FROM sys.symmetric_keys WHERE name = '##MS_DatabaseMasterKey##';
GO

-- Dummy-Credential für alle Varianten (PolyBase für Oracle verlangt eine Credential)
IF NOT EXISTS (SELECT 1 FROM sys.database_scoped_credentials WHERE name = 'cred_mtls_test')
    CREATE DATABASE SCOPED CREDENTIAL cred_mtls_test
        WITH IDENTITY = 'BI_DM_EXPORT', SECRET = 'dummy';
GO


-- =====================================================================
-- 1) Variante D: nur TCPS, ohne Client-Zertifikat
--    Prüft Netzwerk, Port 57577 und Serverzertifikat.
--    ERWARTET: ORA-01017 (falsches Passwort) = TCPS-Verbindung steht, nur die
--    Anmeldung scheitert -> das ist hier ein GUTES Ergebnis.
--    Timeout = Firewall/Hostname, SSL-/Zertifikatsfehler = Truststore.
-- =====================================================================
IF OBJECT_ID('dbo.ext_mtls_dual') IS NOT NULL DROP EXTERNAL TABLE dbo.ext_mtls_dual;
IF EXISTS (SELECT 1 FROM sys.external_data_sources WHERE name = 'Oracle-MTLS-TEST')
    DROP EXTERNAL DATA SOURCE [Oracle-MTLS-TEST];
GO
CREATE EXTERNAL DATA SOURCE [Oracle-MTLS-TEST]
WITH (
    LOCATION = 'oracle://l9800022db.dst.baintern.de:57577',
    CONNECTION_OPTIONS = 'ServiceName=ISTAT;EncryptionMethod=1;Truststore=E:\Wallet\BI_DM_EXPORT\cwallet.sso;ValidateServerCertificate=1;HostNameInCertificate=l9800022db.dst.baintern.de;LoginTimeout=30',
    PUSHDOWN = ON,
    CREDENTIAL = cred_mtls_test
);
GO
CREATE EXTERNAL TABLE dbo.ext_mtls_dual (DUMMY VARCHAR(1) COLLATE Latin1_General_100_BIN2_UTF8)
WITH (LOCATION = '[ISTAT].[SYS].[DUAL]', DATA_SOURCE = [Oracle-MTLS-TEST]);
GO
SELECT * FROM dbo.ext_mtls_dual;
GO

-- 1b) Nur falls D mit Zertifikats-/SSL-Fehler scheitert: Serverzertifikat
--     NICHT prüfen (nur zur Eingrenzung, nie produktiv!)
/*
IF OBJECT_ID('dbo.ext_mtls_dual') IS NOT NULL DROP EXTERNAL TABLE dbo.ext_mtls_dual;
IF EXISTS (SELECT 1 FROM sys.external_data_sources WHERE name = 'Oracle-MTLS-TEST')
    DROP EXTERNAL DATA SOURCE [Oracle-MTLS-TEST];
GO
CREATE EXTERNAL DATA SOURCE [Oracle-MTLS-TEST]
WITH (
    LOCATION = 'oracle://l9800022db.dst.baintern.de:57577',
    CONNECTION_OPTIONS = 'ServiceName=ISTAT;EncryptionMethod=1;ValidateServerCertificate=0;LoginTimeout=30',
    PUSHDOWN = ON,
    CREDENTIAL = cred_mtls_test
);
GO
CREATE EXTERNAL TABLE dbo.ext_mtls_dual (DUMMY VARCHAR(1) COLLATE Latin1_General_100_BIN2_UTF8)
WITH (LOCATION = '[ISTAT].[SYS].[DUAL]', DATA_SOURCE = [Oracle-MTLS-TEST]);
GO
SELECT * FROM dbo.ext_mtls_dual;
GO
*/


-- =====================================================================
-- 2) Variante A (HAUPTTEST): Client-Zertifikat aus Auto-Login-Wallet,
--    ohne Benutzer/Passwort (AuthenticationMethod=11)
--    ERWARTET: eine Zeile mit DUMMY = 'X'.
-- =====================================================================
IF OBJECT_ID('dbo.ext_mtls_dual') IS NOT NULL DROP EXTERNAL TABLE dbo.ext_mtls_dual;
IF EXISTS (SELECT 1 FROM sys.external_data_sources WHERE name = 'Oracle-MTLS-TEST')
    DROP EXTERNAL DATA SOURCE [Oracle-MTLS-TEST];
GO
CREATE EXTERNAL DATA SOURCE [Oracle-MTLS-TEST]
WITH (
    LOCATION = 'oracle://l9800022db.dst.baintern.de:57577',
    CONNECTION_OPTIONS = 'ServiceName=ISTAT;EncryptionMethod=1;AuthenticationMethod=11;Keystore=E:\Wallet\BI_DM_EXPORT\cwallet.sso;Truststore=E:\Wallet\BI_DM_EXPORT\cwallet.sso;ValidateServerCertificate=1;HostNameInCertificate=l9800022db.dst.baintern.de;LoginTimeout=120',
    PUSHDOWN = ON,
    CREDENTIAL = cred_mtls_test
);
GO
CREATE EXTERNAL TABLE dbo.ext_mtls_dual (DUMMY VARCHAR(1) COLLATE Latin1_General_100_BIN2_UTF8)
WITH (LOCATION = '[ISTAT].[SYS].[DUAL]', DATA_SOURCE = [Oracle-MTLS-TEST]);
GO
SELECT * FROM dbo.ext_mtls_dual;
GO

-- 2b) Variante A2: wie A, aber zweiter Knoten l9801022db
IF OBJECT_ID('dbo.ext_mtls_dual') IS NOT NULL DROP EXTERNAL TABLE dbo.ext_mtls_dual;
IF EXISTS (SELECT 1 FROM sys.external_data_sources WHERE name = 'Oracle-MTLS-TEST')
    DROP EXTERNAL DATA SOURCE [Oracle-MTLS-TEST];
GO
CREATE EXTERNAL DATA SOURCE [Oracle-MTLS-TEST]
WITH (
    LOCATION = 'oracle://l9801022db.dst.baintern.de:57577',
    CONNECTION_OPTIONS = 'ServiceName=ISTAT;EncryptionMethod=1;AuthenticationMethod=11;Keystore=E:\Wallet\BI_DM_EXPORT\cwallet.sso;Truststore=E:\Wallet\BI_DM_EXPORT\cwallet.sso;ValidateServerCertificate=1;HostNameInCertificate=l9801022db.dst.baintern.de;LoginTimeout=60',
    PUSHDOWN = ON,
    CREDENTIAL = cred_mtls_test
);
GO
CREATE EXTERNAL TABLE dbo.ext_mtls_dual (DUMMY VARCHAR(1) COLLATE Latin1_General_100_BIN2_UTF8)
WITH (LOCATION = '[ISTAT].[SYS].[DUAL]', DATA_SOURCE = [Oracle-MTLS-TEST]);
GO
SELECT * FROM dbo.ext_mtls_dual;
GO


-- =====================================================================
-- 3) Variante B: wie A, aber Wallet im PKCS#12-Format (ewallet.p12)
--    mit KeystorePassword. Nur falls A den .sso-Wallet nicht lesen kann.
--    <WALLET_PASSWORT> NUR zur Laufzeit eintragen, danach wieder entfernen,
--    nicht speichern / nicht committen!
-- =====================================================================
/*
IF OBJECT_ID('dbo.ext_mtls_dual') IS NOT NULL DROP EXTERNAL TABLE dbo.ext_mtls_dual;
IF EXISTS (SELECT 1 FROM sys.external_data_sources WHERE name = 'Oracle-MTLS-TEST')
    DROP EXTERNAL DATA SOURCE [Oracle-MTLS-TEST];
GO
CREATE EXTERNAL DATA SOURCE [Oracle-MTLS-TEST]
WITH (
    LOCATION = 'oracle://l9800022db.dst.baintern.de:57577',
    CONNECTION_OPTIONS = 'ServiceName=ISTAT;EncryptionMethod=1;AuthenticationMethod=11;Keystore=E:\Wallet\BI_DM_EXPORT\ewallet.p12;KeystorePassword=<WALLET_PASSWORT>;Truststore=E:\Wallet\BI_DM_EXPORT\ewallet.p12;TruststorePassword=<WALLET_PASSWORT>;ValidateServerCertificate=1;HostNameInCertificate=l9800022db.dst.baintern.de;LoginTimeout=30',
    PUSHDOWN = ON,
    CREDENTIAL = cred_mtls_test
);
GO
CREATE EXTERNAL TABLE dbo.ext_mtls_dual (DUMMY VARCHAR(1) COLLATE Latin1_General_100_BIN2_UTF8)
WITH (LOCATION = '[ISTAT].[SYS].[DUAL]', DATA_SOURCE = [Oracle-MTLS-TEST]);
GO
SELECT * FROM dbo.ext_mtls_dual;
GO
*/


-- =====================================================================
-- 4) Variante C (nur Diagnose): AuthenticationMethod=12 = Zertifikat UND
--    Benutzer/Passwort aus der Credential (hier Dummy).
--    ERWARTET: ORA-01017 o. ä. = Zertifikat wurde beim Handshake akzeptiert,
--    nur die Passwort-Anmeldung scheitert. Hilft bei der Eingrenzung,
--    wenn A mit einem unklaren Fehler abbricht.
-- =====================================================================
/*
IF OBJECT_ID('dbo.ext_mtls_dual') IS NOT NULL DROP EXTERNAL TABLE dbo.ext_mtls_dual;
IF EXISTS (SELECT 1 FROM sys.external_data_sources WHERE name = 'Oracle-MTLS-TEST')
    DROP EXTERNAL DATA SOURCE [Oracle-MTLS-TEST];
GO
CREATE EXTERNAL DATA SOURCE [Oracle-MTLS-TEST]
WITH (
    LOCATION = 'oracle://l9800022db.dst.baintern.de:57577',
    CONNECTION_OPTIONS = 'ServiceName=ISTAT;EncryptionMethod=1;AuthenticationMethod=12;Keystore=E:\Wallet\BI_DM_EXPORT\cwallet.sso;Truststore=E:\Wallet\BI_DM_EXPORT\cwallet.sso;ValidateServerCertificate=1;HostNameInCertificate=l9800022db.dst.baintern.de;LoginTimeout=30',
    PUSHDOWN = ON,
    CREDENTIAL = cred_mtls_test
);
GO
CREATE EXTERNAL TABLE dbo.ext_mtls_dual (DUMMY VARCHAR(1) COLLATE Latin1_General_100_BIN2_UTF8)
WITH (LOCATION = '[ISTAT].[SYS].[DUAL]', DATA_SOURCE = [Oracle-MTLS-TEST]);
GO
SELECT * FROM dbo.ext_mtls_dual;
GO
*/


-- =====================================================================
-- 5) Nach erfolgreicher Variante A (oder B): echte Daten + Pushdown + Failover
--    Data Source aus der erfolgreichen Variante bleibt bestehen.
-- =====================================================================
-- 5a) Echte Ext-Tabelle auf die Metadaten-View (wie SCR07/SCR09 der Pakete)
--     Spaltenliste bei Bedarf an die View anpassen.
/*
IF OBJECT_ID('dbo.ext_mtls_ddl') IS NOT NULL DROP EXTERNAL TABLE dbo.ext_mtls_ddl;
GO
CREATE EXTERNAL TABLE dbo.ext_mtls_ddl (
    THMNAME VARCHAR(128) COLLATE Latin1_General_100_BIN2_UTF8,
    TABNAME VARCHAR(128) COLLATE Latin1_General_100_BIN2_UTF8
)
WITH (LOCATION = '[ISTAT].[STATRT].[VM_DDL_SQL_SERVER]', DATA_SOURCE = [Oracle-MTLS-TEST]);
GO
-- Mit WHERE -> muss per Pushdown schnell zurückkommen
SELECT TOP 10 * FROM dbo.ext_mtls_ddl WHERE THMNAME = 'THM_DWH_BIODATA';
SELECT COUNT(*) AS Anzahl FROM dbo.ext_mtls_ddl;
GO
*/

-- 5b) Failover: wie Variante A, zusätzlich zweiter Knoten über AlternateServers
/*
IF OBJECT_ID('dbo.ext_mtls_ddl') IS NOT NULL DROP EXTERNAL TABLE dbo.ext_mtls_ddl;
IF OBJECT_ID('dbo.ext_mtls_dual') IS NOT NULL DROP EXTERNAL TABLE dbo.ext_mtls_dual;
IF EXISTS (SELECT 1 FROM sys.external_data_sources WHERE name = 'Oracle-MTLS-TEST')
    DROP EXTERNAL DATA SOURCE [Oracle-MTLS-TEST];
GO
CREATE EXTERNAL DATA SOURCE [Oracle-MTLS-TEST]
WITH (
    LOCATION = 'oracle://l9800022db.dst.baintern.de:57577',
    CONNECTION_OPTIONS = 'ServiceName=ISTAT;EncryptionMethod=1;AuthenticationMethod=11;Keystore=E:\Wallet\BI_DM_EXPORT\cwallet.sso;Truststore=E:\Wallet\BI_DM_EXPORT\cwallet.sso;ValidateServerCertificate=1;AlternateServers=(HostName=l9801022db.dst.baintern.de:PortNumber=57577:ServiceName=ISTAT);LoginTimeout=30',
    PUSHDOWN = ON,
    CREDENTIAL = cred_mtls_test
);
GO
CREATE EXTERNAL TABLE dbo.ext_mtls_dual (DUMMY VARCHAR(1) COLLATE Latin1_General_100_BIN2_UTF8)
WITH (LOCATION = '[ISTAT].[SYS].[DUAL]', DATA_SOURCE = [Oracle-MTLS-TEST]);
GO
SELECT * FROM dbo.ext_mtls_dual;
GO
*/
-- Hinweis 5b: HostNameInCertificate fehlt hier absichtlich, da zwei Hosts.
-- Falls die Prüfung dann scheitert: Name aus dem Serverzertifikat (z. B. SAN)
-- bei Andreas erfragen.


-- =====================================================================
-- 7) Netzwerk-Diagnose (PowerShell auf q0003713, NICHT in SSMS)
--    Zeigt, ob Knoten 1 nach dem Handshake auf einen anderen Port/Host
--    umleitet, der von q0003713 aus gesperrt ist.
-- =====================================================================
/*
   a) IP von Knoten 1 ermitteln:
        Resolve-DnsName l9800022db.dst.baintern.de

   b) In SSMS Variante A (Block 2, LoginTimeout=120) starten - hängt ca. 2 min.

   c) WÄHREND SSMS hängt, in PowerShell 2-3 Mal ausführen (<IP> ersetzen):
        Get-NetTCPConnection -RemoteAddress <IP> | Select-Object LocalPort, RemoteAddress, RemotePort, State, OwningProcess
        Get-NetTCPConnection -State SynSent | Select-Object RemoteAddress, RemotePort, OwningProcess

   Auswertung:
   • Zusätzliche Verbindung auf anderen Port/IP im Status SynSent
       -> Redirect wird von der Firewall blockiert -> Freischaltung dieses Ports beantragen.
   • Nur Port 57577 im Status Established
       -> Verbindung steht, Server antwortet nicht -> Login auf Knoten 1, Listener-Log (Andreas).
   • 57577 verschwindet, nichts Neues
       -> Server beendet die Verbindung -> Listener-Log (Andreas).

   Optional, falls vorhanden:
   • sqlplus (where sqlplus) mit sqlnet-Trace -> zeigt Redirect/Login-Schritte im Klartext.
   • openssl s_client -connect l9800022db.dst.baintern.de:57577 -showcerts
       -> Serverzertifikat, TLS-Version, "Acceptable client certificate CA names".
*/


-- =====================================================================
-- 6) Aufräumen
-- =====================================================================
/*
IF OBJECT_ID('dbo.ext_mtls_ddl') IS NOT NULL DROP EXTERNAL TABLE dbo.ext_mtls_ddl;
IF OBJECT_ID('dbo.ext_mtls_dual') IS NOT NULL DROP EXTERNAL TABLE dbo.ext_mtls_dual;
IF EXISTS (SELECT 1 FROM sys.external_data_sources WHERE name = 'Oracle-MTLS-TEST')
    DROP EXTERNAL DATA SOURCE [Oracle-MTLS-TEST];
IF EXISTS (SELECT 1 FROM sys.database_scoped_credentials WHERE name = 'cred_mtls_test')
    DROP DATABASE SCOPED CREDENTIAL cred_mtls_test;
GO
*/
