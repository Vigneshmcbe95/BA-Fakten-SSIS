-- Test 5: Gesamttest mTLS vor der Umsetzung in Fakten/DIM
-- Ausführen auf q0003713\abnahme21, DB msi_dm_bst_v3, komplettes Skript (F5).
-- SSMS läuft bei Fehlern in einem Batch weiter, jede Variante hat eigene Objekte.
-- Ergebnisse (Grid + Messages) als Screenshot schicken.
--
-- V1: nur ANO-Verschlüsselung aus (EncryptionLevel=0)              -> reicht das allein?
-- V2: ANO-Verschlüsselung + Prüfsumme aus (+ DataIntegrityLevel=0) -> ohne ServerType
-- V3: vollständige Test-4-Optionen (Referenz)                       -> muss funktionieren
-- V4: wie V3, aber Knoten 2 (l9801022db)                             -> Failover-Verhalten
-- Alle Varianten lesen USER_USERS: zeigt, mit welchem Oracle-Benutzer wir angemeldet sind.

/* ===== Aufräumen früherer Läufe ===== */
IF OBJECT_ID('dbo.ext_mtls_v1') IS NOT NULL DROP EXTERNAL TABLE dbo.ext_mtls_v1;
IF OBJECT_ID('dbo.ext_mtls_v2') IS NOT NULL DROP EXTERNAL TABLE dbo.ext_mtls_v2;
IF OBJECT_ID('dbo.ext_mtls_v3') IS NOT NULL DROP EXTERNAL TABLE dbo.ext_mtls_v3;
IF OBJECT_ID('dbo.ext_mtls_v3_tab') IS NOT NULL DROP EXTERNAL TABLE dbo.ext_mtls_v3_tab;
IF OBJECT_ID('dbo.ext_mtls_v4') IS NOT NULL DROP EXTERNAL TABLE dbo.ext_mtls_v4;
IF EXISTS (SELECT 1 FROM sys.external_data_sources WHERE name = 'Oracle-MTLS-V1') DROP EXTERNAL DATA SOURCE [Oracle-MTLS-V1];
IF EXISTS (SELECT 1 FROM sys.external_data_sources WHERE name = 'Oracle-MTLS-V2') DROP EXTERNAL DATA SOURCE [Oracle-MTLS-V2];
IF EXISTS (SELECT 1 FROM sys.external_data_sources WHERE name = 'Oracle-MTLS-V3') DROP EXTERNAL DATA SOURCE [Oracle-MTLS-V3];
IF EXISTS (SELECT 1 FROM sys.external_data_sources WHERE name = 'Oracle-MTLS-V4') DROP EXTERNAL DATA SOURCE [Oracle-MTLS-V4];
GO

/* ===== V1: nur EncryptionLevel=0 ===== */
CREATE EXTERNAL DATA SOURCE [Oracle-MTLS-V1]
WITH (
    LOCATION = 'oracle://l9800022db.dst.baintern.de:57577',
    CONNECTION_OPTIONS = 'ServiceName=ISTAT;EncryptionMethod=1;AuthenticationMethod=11;Keystore=E:\Wallet\BI_DM_EXPORT\cwallet.sso;Truststore=E:\Wallet\BI_DM_EXPORT\cwallet.sso;ValidateServerCertificate=1;HostNameInCertificate=l9800022db.dst.baintern.de;EncryptionLevel=0;LoginTimeout=30',
    PUSHDOWN = ON,
    CREDENTIAL = cred_mtls_test
);
GO
CREATE EXTERNAL TABLE dbo.ext_mtls_v1 (USERNAME VARCHAR(128) COLLATE Latin1_General_100_BIN2_UTF8)
WITH (LOCATION = '[ISTAT].[SYS].[USER_USERS]', DATA_SOURCE = [Oracle-MTLS-V1]);
GO
SELECT 'V1 nur EncryptionLevel=0' AS Variante, USERNAME, SYSDATETIME() AS Zeit FROM dbo.ext_mtls_v1;
GO

/* ===== V2: EncryptionLevel=0 + DataIntegrityLevel=0 ===== */
CREATE EXTERNAL DATA SOURCE [Oracle-MTLS-V2]
WITH (
    LOCATION = 'oracle://l9800022db.dst.baintern.de:57577',
    CONNECTION_OPTIONS = 'ServiceName=ISTAT;EncryptionMethod=1;AuthenticationMethod=11;Keystore=E:\Wallet\BI_DM_EXPORT\cwallet.sso;Truststore=E:\Wallet\BI_DM_EXPORT\cwallet.sso;ValidateServerCertificate=1;HostNameInCertificate=l9800022db.dst.baintern.de;EncryptionLevel=0;DataIntegrityLevel=0;LoginTimeout=30',
    PUSHDOWN = ON,
    CREDENTIAL = cred_mtls_test
);
GO
CREATE EXTERNAL TABLE dbo.ext_mtls_v2 (USERNAME VARCHAR(128) COLLATE Latin1_General_100_BIN2_UTF8)
WITH (LOCATION = '[ISTAT].[SYS].[USER_USERS]', DATA_SOURCE = [Oracle-MTLS-V2]);
GO
SELECT 'V2 ohne ServerType' AS Variante, USERNAME, SYSDATETIME() AS Zeit FROM dbo.ext_mtls_v2;
GO

/* ===== V3: vollständige Test-4-Optionen (Referenz) ===== */
CREATE EXTERNAL DATA SOURCE [Oracle-MTLS-V3]
WITH (
    LOCATION = 'oracle://l9800022db.dst.baintern.de:57577',
    CONNECTION_OPTIONS = 'ServiceName=ISTAT;EncryptionMethod=1;AuthenticationMethod=11;Keystore=E:\Wallet\BI_DM_EXPORT\cwallet.sso;Truststore=E:\Wallet\BI_DM_EXPORT\cwallet.sso;ValidateServerCertificate=1;HostNameInCertificate=l9800022db.dst.baintern.de;CryptoProtocolVersion=TLSv1.2;EncryptionLevel=0;DataIntegrityLevel=0;ServerType=2;LoginTimeout=30',
    PUSHDOWN = ON,
    CREDENTIAL = cred_mtls_test
);
GO
CREATE EXTERNAL TABLE dbo.ext_mtls_v3 (USERNAME VARCHAR(128) COLLATE Latin1_General_100_BIN2_UTF8)
WITH (LOCATION = '[ISTAT].[SYS].[USER_USERS]', DATA_SOURCE = [Oracle-MTLS-V3]);
GO
SELECT 'V3 Referenz' AS Variante, USERNAME, SYSDATETIME() AS Zeit FROM dbo.ext_mtls_v3;
GO

/* ===== V3 Stabilität: 5 Abfragen hintereinander mit Dauer ===== */
SET NOCOUNT ON;
DECLARE @i INT = 1, @t0 DATETIME2, @n INT;
DECLARE @erg TABLE (Lauf INT, Zeilen INT, Dauer_ms INT);
WHILE @i <= 5
BEGIN
    SET @t0 = SYSDATETIME();
    SELECT @n = COUNT(*) FROM dbo.ext_mtls_v3;
    INSERT @erg VALUES (@i, @n, DATEDIFF(MILLISECOND, @t0, SYSDATETIME()));
    SET @i += 1;
END
SELECT 'V3 Stabilität' AS Test, * FROM @erg;
GO

/* ===== V3 Rechte: welche Tabellen/Views sieht BI_DM_EXPORT? (für den Echtdaten-Test) ===== */
CREATE EXTERNAL TABLE dbo.ext_mtls_v3_tab (
    OWNER      VARCHAR(128) COLLATE Latin1_General_100_BIN2_UTF8,
    TABLE_NAME VARCHAR(128) COLLATE Latin1_General_100_BIN2_UTF8
)
WITH (LOCATION = '[ISTAT].[SYS].[ALL_TABLES]', DATA_SOURCE = [Oracle-MTLS-V3]);
GO
SELECT 'V3 sichtbare Tabellen je Schema' AS Test, OWNER, COUNT(*) AS Anzahl
FROM dbo.ext_mtls_v3_tab
WHERE OWNER NOT IN ('SYS','SYSTEM','XDB','MDSYS','CTXSYS','ORDSYS','WMSYS','OLAPSYS','LBACSYS','DVSYS','AUDSYS','GSMADMIN_INTERNAL','OJVMSYS','DBSNMP','OUTLN','APPQOSSYS')
GROUP BY OWNER
ORDER BY OWNER;
GO

/* ===== V4: Knoten 2 (Failover) ===== */
CREATE EXTERNAL DATA SOURCE [Oracle-MTLS-V4]
WITH (
    LOCATION = 'oracle://l9801022db.dst.baintern.de:57577',
    CONNECTION_OPTIONS = 'ServiceName=ISTAT;EncryptionMethod=1;AuthenticationMethod=11;Keystore=E:\Wallet\BI_DM_EXPORT\cwallet.sso;Truststore=E:\Wallet\BI_DM_EXPORT\cwallet.sso;ValidateServerCertificate=1;HostNameInCertificate=l9801022db.dst.baintern.de;CryptoProtocolVersion=TLSv1.2;EncryptionLevel=0;DataIntegrityLevel=0;ServerType=2;LoginTimeout=30',
    PUSHDOWN = ON,
    CREDENTIAL = cred_mtls_test
);
GO
CREATE EXTERNAL TABLE dbo.ext_mtls_v4 (USERNAME VARCHAR(128) COLLATE Latin1_General_100_BIN2_UTF8)
WITH (LOCATION = '[ISTAT].[SYS].[USER_USERS]', DATA_SOURCE = [Oracle-MTLS-V4]);
GO
SELECT 'V4 Knoten 2' AS Variante, USERNAME, SYSDATETIME() AS Zeit FROM dbo.ext_mtls_v4;
GO

/* ===== Aufräumen (erst nach Auswertung, auskommentiert) =====
DROP EXTERNAL TABLE dbo.ext_mtls_v1;
DROP EXTERNAL TABLE dbo.ext_mtls_v2;
DROP EXTERNAL TABLE dbo.ext_mtls_v3;
DROP EXTERNAL TABLE dbo.ext_mtls_v3_tab;
DROP EXTERNAL TABLE dbo.ext_mtls_v4;
DROP EXTERNAL DATA SOURCE [Oracle-MTLS-V1];
DROP EXTERNAL DATA SOURCE [Oracle-MTLS-V2];
DROP EXTERNAL DATA SOURCE [Oracle-MTLS-V3];
DROP EXTERNAL DATA SOURCE [Oracle-MTLS-V4];
*/
