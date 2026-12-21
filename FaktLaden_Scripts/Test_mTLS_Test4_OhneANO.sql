-- Test 4: mTLS ohne Oracle-Netzverschlüsselung (ANO), wie Andreas' funktionierender Verbindungsstring
-- (IGNORE_ANO_ENCRYPTION_FOR_TCPS = TRUE, SERVER = DEDICATED, SSL_VERSION = 1.2)
-- EncryptionLevel=0 / DataIntegrityLevel=0 = ANO aus, nur TLS
-- ServerType=2 = Dedicated Server

IF OBJECT_ID('dbo.ext_mtls_dual') IS NOT NULL DROP EXTERNAL TABLE dbo.ext_mtls_dual;
IF EXISTS (SELECT 1 FROM sys.external_data_sources WHERE name = 'Oracle-MTLS-TEST')
    DROP EXTERNAL DATA SOURCE [Oracle-MTLS-TEST];
GO
CREATE EXTERNAL DATA SOURCE [Oracle-MTLS-TEST]
WITH (
    LOCATION = 'oracle://l9800022db.dst.baintern.de:57577',
    CONNECTION_OPTIONS = 'ServiceName=ISTAT;EncryptionMethod=1;AuthenticationMethod=11;Keystore=E:\Wallet\BI_DM_EXPORT\cwallet.sso;Truststore=E:\Wallet\BI_DM_EXPORT\cwallet.sso;ValidateServerCertificate=1;HostNameInCertificate=l9800022db.dst.baintern.de;CryptoProtocolVersion=TLSv1.2;EncryptionLevel=0;DataIntegrityLevel=0;ServerType=2;LoginTimeout=60',
    PUSHDOWN = ON,
    CREDENTIAL = cred_mtls_test
);
GO
CREATE EXTERNAL TABLE dbo.ext_mtls_dual (DUMMY VARCHAR(1) COLLATE Latin1_General_100_BIN2_UTF8)
WITH (LOCATION = '[ISTAT].[SYS].[DUAL]', DATA_SOURCE = [Oracle-MTLS-TEST]);
GO
SELECT * FROM dbo.ext_mtls_dual;
GO
