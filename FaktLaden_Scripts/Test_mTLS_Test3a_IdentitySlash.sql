IF NOT EXISTS (SELECT 1 FROM sys.database_scoped_credentials WHERE name = 'cred_mtls_test2')
    CREATE DATABASE SCOPED CREDENTIAL cred_mtls_test2 WITH IDENTITY = '/', SECRET = 'dummy';
GO
IF OBJECT_ID('dbo.ext_mtls_dual') IS NOT NULL DROP EXTERNAL TABLE dbo.ext_mtls_dual;
IF EXISTS (SELECT 1 FROM sys.external_data_sources WHERE name = 'Oracle-MTLS-TEST')
    DROP EXTERNAL DATA SOURCE [Oracle-MTLS-TEST];
GO
CREATE EXTERNAL DATA SOURCE [Oracle-MTLS-TEST]
WITH (
    LOCATION = 'oracle://l9800022db.dst.baintern.de:57577',
    CONNECTION_OPTIONS = 'ServiceName=ISTAT;EncryptionMethod=1;AuthenticationMethod=11;Keystore=E:\Wallet\BI_DM_EXPORT\cwallet.sso;Truststore=E:\Wallet\BI_DM_EXPORT\cwallet.sso;ValidateServerCertificate=1;HostNameInCertificate=l9800022db.dst.baintern.de;LoginTimeout=60',
    PUSHDOWN = ON,
    CREDENTIAL = cred_mtls_test2
);
GO
CREATE EXTERNAL TABLE dbo.ext_mtls_dual (DUMMY VARCHAR(1) COLLATE Latin1_General_100_BIN2_UTF8)
WITH (LOCATION = '[ISTAT].[SYS].[DUAL]', DATA_SOURCE = [Oracle-MTLS-TEST]);
GO
SELECT * FROM dbo.ext_mtls_dual;
GO
