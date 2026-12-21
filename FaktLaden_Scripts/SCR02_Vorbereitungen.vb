Option Explicit On
Option Strict On

Imports System
Imports System.Data.SqlClient
Imports Microsoft.SqlServer.Dts.Runtime

' =============================================================================
'  Skript       : SCR_02_Vorbereitungen
'  Paket        : Fakten Laden (SSIS)
'  Zweck        : Einmalige Umgebungsvorbereitung: Arbeitsliste /
'                 Fehlerhistorie, PolyBase Master Key, Credential, External
'                 Data Source, ext-Schema, externe DDL-Tabelle und lokale
'                 dbo-Kopie.
'  Anmeldung    : BA::WalletPfad gesetzt -> Oracle-Anmeldung per Zertifikat
'                 (mTLS, IDENTIFIED EXTERNALLY), sonst Kennwort (BA::CredKennwort)
'  Wiederholung : 3 Versuche je SQL-Anweisung, 30 s Wartezeit
'  Protokoll    : Nur SSIS-Events (FireInformation / FireError)
' =============================================================================
<Microsoft.SqlServer.Dts.Tasks.ScriptTask.SSISScriptTaskEntryPointAttribute()>
<CLSCompliant(False)>
Partial Public Class ScriptMain
    Inherits Microsoft.SqlServer.Dts.Tasks.ScriptTask.VSTARTScriptObjectModelBase

    ' -------------------------------------------------------------------------
    ' Konstanten
    ' -------------------------------------------------------------------------
    Private Const SKRIPT_NAME As String = "SCR_02_Vorbereitungen"
    Private Const CONN_NAME As String = "Verbindung"
    Private Const MAX_VERSUCHE As Integer = 3
    Private Const WARTE_SEK As Integer = 30

    ' -------------------------------------------------------------------------
    ' SSIS-Variablen (werden einmalig geladen)
    ' -------------------------------------------------------------------------
    Private _server As String = String.Empty
    Private _datenbank As String = String.Empty
    Private _credBenutzer As String = String.Empty
    Private _credKennwort As String = String.Empty
    Private _extSourceName As String = String.Empty
    Private _extSourceLocation As String = String.Empty
    Private _extTabSchema As String = String.Empty
    Private _extTabDDLName As String = String.Empty
    Private _extTabDDLLocation As String = String.Empty
    Private _steuerlistenTabelle As String = String.Empty
    Private _partitionSchema As String = String.Empty
    Private _credName As String = String.Empty
    Private _extLoginTimeout As String = String.Empty
    ' Pfad zum Oracle-Wallet (cwallet.sso). Gesetzt = Zertifikatsanmeldung (mTLS),
    ' leer = Kennwortanmeldung wie bisher.
    Private _walletPfad As String = String.Empty

    ' Platzhalter-SECRET fuer das Credential im Zertifikatsmodus. PolyBase verlangt
    ' ein Credential, Oracle prueft bei IDENTIFIED EXTERNALLY aber nur das Zertifikat.
    Private Const MTLS_PLATZHALTER_SECRET As String = "mTLS-Zertifikat"

    ' -----------------------------------------------------------------------
    ' Main - Einstiegspunkt - steuert den Ablauf des Skripts.
    ' -----------------------------------------------------------------------
    Public Sub Main()

        Log("SCR_02_Vorbereitungen - Start")

        Try
            ' Variablen laden
            VariablenLaden()

            ' Pflichtfelder prüfen
            If Not PflichtfelderPruefen() Then
                Dts.TaskResult = ScriptResults.Failure
                Return
            End If

            Dim connStr As String = HoleVerbindungszeichenfolge()

            ' -- Schritt 0: Legacy Cardinality Estimator ausschalten ----------
            ' PolyBase-Abfragen scheitern, wenn LEGACY_CARDINALITY_ESTIMATION an
            ' ist. Deshalb hier VOR dem ersten PolyBase-Zugriff (Schritt 8) aus-
            ' schalten; SCR22 schaltet es am Paketende wieder ein.
            Log("Schritt 0: Legacy Cardinality Estimator pruefen")
            LegacyCEAusschalten(connStr)

            ' -- Schritt 1: ETL_Fakt_Arbeitsliste sicherstellen -------------------
            Log("Schritt 1: ETL_Fakt_Arbeitsliste sicherstellen")
            ArbeitslisteSicherstellen(connStr)

            ' -- Schritt 1b: Mapping-Funktion vf_ -> tf_ sicherstellen ----------
            ' Zentrale Regel: Steuerliste kann den Oracle-Objektnamen 'vf_...'
            ' (View) enthalten, die Parametertabelle ist auf die Zieltabelle
            ' 'tf_...' geschluesselt. Diese Funktion bildet vf_ -> tf_ ab und
            ' wird in allen Parameter-Lookups verwendet, damit STL und
            ' Parametertabelle zusammenpassen.
            Log("Schritt 1b: Mapping-Funktion dbo.fn_ParamVerfahren sicherstellen")
            ParamVerfahrenFunktionSicherstellen(connStr)

            ' -- Schritt 2: ETL_Fakt_FehlerHistorie sicherstellen -----------------
            Log("Schritt 2: ETL_Fakt_FehlerHistorie sicherstellen")
            FehlerHistorieSicherstellen(connStr)

            ' -- Schritt 3: PolyBase Master Key ------------------------------
            Log("Schritt 3: PolyBase Master Key pruefen")
            MasterKeyPruefen(connStr)

            ' -- Schritt 3a: Eigene PolyBase-Objekte loeschen ----------------
            Log("Schritt 3a: Eigene PolyBase-Objekte loeschen")
            EigeneObjekteLoeschen(connStr)

            ' -- Schritt 4: PolyBase Credential ------------------------------
            Log("Schritt 4: PolyBase Credential pruefen")
            CredentialPruefen(connStr)

            ' -- Schritt 5: External Data Source -----------------------------
            Log("Schritt 5: External Data Source pruefen")
            ExtDataSourcePruefen(connStr)

            ' -- Schritt 6: ext Schema ---------------------------------------
            Log("Schritt 6: Schema [" & _extTabSchema & "] pruefen")
            SchemaPruefen(connStr)

            ' -- Schritt 7: Externe DDL-Tabelle ------------------------------
            Log("Schritt 7: Externe DDL-Tabelle [" & _extTabSchema & "." & _extTabDDLName & "] pruefen")
            ExtDDLTabellePruefen(connStr)

            ' -- Schritt 7a: Externe Partitionssicht-Tabelle -----------------
            Log("Schritt 7a: Externe Partitionssicht [" & _extTabSchema & ".v_partition_info] pruefen")
            ExtPartitionInfoTabellePruefen(connStr)

            ' -- Schritt 7b: Externe Abhaengigkeiten (View -> Basistabelle) --
            Log("Schritt 7b: Externe Abhaengigkeiten [" & _extTabSchema & ".all_dependencies] pruefen")
            ExtAbhaengigkeitenPruefen(connStr)

            ' -- Schritt 8: Lokale DBO-Kopie der DDL-Tabelle erstellen -------
            Log("Schritt 8: Lokale dbo-Kopie [dbo." & _extTabDDLName & "] erstellen")
            DboKopieErstellen(connStr)

            Log("SCR_01_Vorbereitungen erfolgreich abgeschlossen.")

            Dts.TaskResult = ScriptResults.Success

        Catch ex As Exception
            LogFehler("Kritischer Fehler in " & SKRIPT_NAME & ": " & ex.Message)
            Dts.TaskResult = ScriptResults.Failure
        End Try

    End Sub

    ' -----------------------------------------------------------------------
    ' DboKopieErstellen - Erstellt / aktualisiert die lokale dbo-Kopie der
    ' Oracle-DDL-Sicht.
    ' -----------------------------------------------------------------------
    Private Sub DboKopieErstellen(connStr As String)

        Dim zielTabelle As String = "dbo." & _extTabDDLName
        Dim quellTabelle As String = _extTabSchema & "." & _extTabDDLName

        ' Ziel-Tabelle löschen falls vorhanden
        Dim sqlDrop As String =
            "IF OBJECT_ID(N'" & zielTabelle & "', N'U') IS NOT NULL " &
            "    DROP TABLE " & zielTabelle & ";"
        SqlAusfuehren(connStr, sqlDrop, "dbo-Kopie löschen")
        Log("  Alte dbo-Kopie geloescht (falls vorhanden)")

        ' Neu befüllen per SELECT INTO — COLNAME lowercase für Vergleich in SCR04
        Dim sqlSelectInto As String =
            "SELECT " &
            "    LOWER(LTRIM(RTRIM(THMNAME)))  AS THMNAME, " &
            "    LOWER(LTRIM(RTRIM(TABNAME)))  AS TABNAME, " &
            "    LOWER(LTRIM(RTRIM(COLNAME)))  AS COLNAME, " &
            "    COLNO, IS_NULLABLE, COLLENGTH, PRECISION, SCALE, TYPNAME " &
            "INTO " & zielTabelle & " " &
            "FROM " & quellTabelle & ";"
        Dim zeilen As Integer = SqlAusfuehren(connStr, sqlSelectInto, "dbo-Kopie SELECT INTO")
        Log("  dbo-Kopie erstellt: " & zielTabelle & " | Zeilen: " & zeilen.ToString())

        ' Index auf TABNAME + COLNAME:
        '   → Non-Clustered Index — optimal für den Lookup in SCR04:
        '     WHERE TABNAME = @t AND COLNAME IN ('mow_id','monid')
        '   → TABNAME als führende Spalte (Equality-Prädikat)
        '   → COLNAME als zweite Spalte (IN-Prädikat)
        Dim idxName As String = "IX_" & _extTabDDLName & "_TABNAME_COLNAME"
        Dim sqlIndex As String =
            "CREATE NONCLUSTERED INDEX [" & idxName & "] " &
            "ON " & zielTabelle & " (TABNAME, COLNAME);"
        SqlAusfuehren(connStr, sqlIndex, "Index erstellen")
        Log("  Index erstellt: " & idxName & " (TABNAME, COLNAME)")

    End Sub

    ' -----------------------------------------------------------------------
    ' VariablenLaden - Liest die benoetigten SSIS-Variablen in Modulfelder
    ' ein.
    ' -----------------------------------------------------------------------
    Private Sub VariablenLaden()

        _server = Dts.Variables("BA::Server").Value.ToString().Trim()
        _datenbank = Dts.Variables("BA::Datenbank").Value.ToString().Trim()
        _credBenutzer = Dts.Variables("BA::CredBenutzername").Value.ToString().Trim()
        _credKennwort = Dts.Variables("BA::CredKennwort").Value.ToString().Trim()
        _extSourceName = Dts.Variables("BA::ExtSourceName").Value.ToString().Trim()
        _extSourceLocation = Dts.Variables("BA::ExtSourceLocation").Value.ToString().Trim()
        _extTabSchema = Dts.Variables("BA::ExtTableSchema").Value.ToString().Trim()
        _extTabDDLName = Dts.Variables("BA::ExtTableName").Value.ToString().Trim()
        _extTabDDLLocation = Dts.Variables("BA::ExtTableLocation").Value.ToString().Trim()
        _steuerlistenTabelle = Dts.Variables("BA::SteuerlistenTabelle").Value.ToString().Trim()
        _partitionSchema = Dts.Variables("BA::partition_schema").Value.ToString().Trim()
        _extLoginTimeout = Dts.Variables("BA::LoginTimeout").Value.ToString().Trim()
        _walletPfad = LeseVariableOptional("BA::WalletPfad")
        _credName = _server & "_" & _credBenutzer & "_FAKT"

        Log("Steuerlisten-Tabelle: dbo." & _steuerlistenTabelle)
        If IstZertifikatsModus() Then
            Log("Anmeldeart: ZERTIFIKAT (mTLS), Wallet: " & _walletPfad)
        Else
            Log("Anmeldeart: KENNWORT")
        End If

    End Sub

    ' -----------------------------------------------------------------------
    ' IstZertifikatsModus - True, wenn die Oracle-Anmeldung per Zertifikat
    ' (mTLS, Wallet) statt per Kennwort erfolgt.
    ' -----------------------------------------------------------------------
    Private Function IstZertifikatsModus() As Boolean
        Return Not String.IsNullOrEmpty(_walletPfad)
    End Function

    ' -----------------------------------------------------------------------
    ' LeseVariableOptional - Liest eine SSIS-Variable; liefert leer, wenn sie
    ' im Paket (noch) nicht existiert oder nicht freigegeben ist.
    ' -----------------------------------------------------------------------
    Private Function LeseVariableOptional(name As String) As String
        Try
            Return Dts.Variables(name).Value.ToString().Trim()
        Catch
            Return String.Empty
        End Try
    End Function

    ' -----------------------------------------------------------------------
    ' PflichtfelderPruefen - Prueft, ob alle Pflichtvariablen / -parameter
    ' vorhanden sind.
    ' -----------------------------------------------------------------------
    Private Function PflichtfelderPruefen() As Boolean

        Dim fehlend As New System.Text.StringBuilder()

        If String.IsNullOrEmpty(_server) Then fehlend.AppendLine("  → BA::Server")
        If String.IsNullOrEmpty(_datenbank) Then fehlend.AppendLine("  → BA::Datenbank")
        If String.IsNullOrEmpty(_credBenutzer) Then fehlend.AppendLine("  → BA::CredBenutzername")
        ' Kennwort nur im Kennwortmodus Pflicht
        If Not IstZertifikatsModus() AndAlso String.IsNullOrEmpty(_credKennwort) Then fehlend.AppendLine("  → BA::CredKennwort")
        ' Im Zertifikatsmodus muss das Wallet auf dem Server liegen
        If IstZertifikatsModus() AndAlso Not System.IO.File.Exists(_walletPfad) Then
            fehlend.AppendLine("  → BA::WalletPfad: Datei nicht gefunden (" & _walletPfad & ")")
        End If
        If String.IsNullOrEmpty(_extSourceName) Then fehlend.AppendLine("  → BA::ExtSourceName")
        If String.IsNullOrEmpty(_extSourceLocation) Then fehlend.AppendLine("  → BA::ExtSourceLocation")
        If String.IsNullOrEmpty(_extTabSchema) Then fehlend.AppendLine("  → BA::ExtTableSchema")
        If String.IsNullOrEmpty(_extTabDDLName) Then fehlend.AppendLine("  → BA::ExtTableName")
        If String.IsNullOrEmpty(_extTabDDLLocation) Then fehlend.AppendLine("  → BA::ExtTableLocation")
        If String.IsNullOrEmpty(_partitionSchema) Then fehlend.AppendLine("  → BA::partition_schema")

        If fehlend.Length > 0 Then
            LogFehler("Pflichtfelder fehlen:" & Environment.NewLine & fehlend.ToString())
            Return False
        End If

        Log("Pflichtfelder-Pruefung: alle Variablen vorhanden ")
        Return True

    End Function

    ' -----------------------------------------------------------------------
    ' ParamVerfahrenFunktionSicherstellen - Legt die zentrale Mapping-Funktion
    ' dbo.fn_ParamVerfahren an (vf_ -> tf_). Wird in allen Parameter-Lookups
    ' verwendet: in der Steuerliste kann der Oracle-View-Name 'vf_...' stehen,
    ' die Parametertabelle ist aber auf die Zieltabelle 'tf_...' geschluesselt.
    ' Andere Namen bleiben unveraendert.
    ' -----------------------------------------------------------------------
    Private Sub ParamVerfahrenFunktionSicherstellen(connStr As String)
        Dim sql As String =
"CREATE OR ALTER FUNCTION dbo.fn_ParamVerfahren(@v sysname)
RETURNS sysname
AS
BEGIN
    RETURN CASE WHEN LOWER(LEFT(@v, 3)) = 'vf_'
                THEN 'tf_' + SUBSTRING(@v, 4, 4000)
                ELSE @v END
END"
        SqlAusfuehren(connStr, sql, "fn_ParamVerfahren sicherstellen")
        Log("Mapping-Funktion dbo.fn_ParamVerfahren: geprueft/angelegt ")
    End Sub

    ' -----------------------------------------------------------------------
    ' ArbeitslisteSicherstellen - Stellt sicher, dass
    ' dbo.ETL_Fakt_Arbeitsliste existiert.
    ' -----------------------------------------------------------------------
    Private Sub ArbeitslisteSicherstellen(connStr As String)

        Dim sql As String =
"IF NOT EXISTS (
    SELECT 1 FROM sys.tables
    WHERE  name      = 'ETL_Fakt_Arbeitsliste'
    AND    schema_id = SCHEMA_ID('dbo')
)
BEGIN
    CREATE TABLE dbo.ETL_Fakt_Arbeitsliste
    (
        ID             INT           IDENTITY(1,1) PRIMARY KEY,
        RunID          INT           NULL,
        Verfahren      VARCHAR(200)  NOT NULL,
        Themengebiet   VARCHAR(200)  NULL,
        Status         VARCHAR(50)   NOT NULL DEFAULT 'AUSSTEHEND',
        LetzterSchritt VARCHAR(100)  NULL,
        Versuche       INT           NOT NULL DEFAULT 0,
        Fehlermeldung  NVARCHAR(4000) NULL,
        AktualisiertAm DATETIME      NOT NULL DEFAULT GETDATE()
    );
    PRINT 'ETL_Fakt_Arbeitsliste wurde neu angelegt.';
END
ELSE
    PRINT 'ETL_Fakt_Arbeitsliste bereits vorhanden.';"

        SqlAusfuehren(connStr, sql, "ETL_Fakt_Arbeitsliste sicherstellen")
        Log("ETL_Fakt_Arbeitsliste: geprueft/angelegt ")

    End Sub

    ' -----------------------------------------------------------------------
    ' FehlerHistorieSicherstellen - Stellt sicher, dass
    ' dbo.ETL_Fakt_FehlerHistorie existiert.
    ' -----------------------------------------------------------------------
    Private Sub FehlerHistorieSicherstellen(connStr As String)

        Dim sql As String =
"IF NOT EXISTS (
    SELECT 1 FROM sys.tables
    WHERE  name      = 'ETL_Fakt_FehlerHistorie'
    AND    schema_id = SCHEMA_ID('dbo')
)
BEGIN
    CREATE TABLE dbo.ETL_Fakt_FehlerHistorie
    (
        ID                 INT            IDENTITY(1,1) PRIMARY KEY,
        Verfahren          VARCHAR(200)   NULL,
        Fehlerbeschreibung NVARCHAR(4000) NOT NULL,
        Fehlerzeit         DATETIME       NOT NULL DEFAULT GETDATE()
    );
    PRINT 'ETL_Fakt_FehlerHistorie wurde neu angelegt.';
END
ELSE
    PRINT 'ETL_Fakt_FehlerHistorie bereits vorhanden.';"

        SqlAusfuehren(connStr, sql, "ETL_Fakt_FehlerHistorie sicherstellen")
        Log("ETL_Fakt_FehlerHistorie: geprueft/angelegt ")

    End Sub

    ' -----------------------------------------------------------------------
    ' LegacyCEAusschalten - Schaltet LEGACY_CARDINALITY_ESTIMATION fuer den
    ' Lauf aus, falls es an ist. Dass es vorher an war, wird als Extended
    ' Property ETL_LegacyCE_WarAn an der Datenbank vermerkt - so weiss SCR22
    ' am Paketende (auch nach einem abgebrochenen Lauf), dass es wieder
    ' eingeschaltet werden muss.
    ' -----------------------------------------------------------------------
    Private Sub LegacyCEAusschalten(connStr As String)

        Dim sql As String =
"IF EXISTS (SELECT 1 FROM sys.database_scoped_configurations
           WHERE name = 'LEGACY_CARDINALITY_ESTIMATION' AND CAST(value AS nvarchar(20)) = N'1')
BEGIN
    IF NOT EXISTS (SELECT 1 FROM sys.extended_properties WHERE class = 0 AND name = N'ETL_LegacyCE_WarAn')
        EXEC sp_addextendedproperty @name = N'ETL_LegacyCE_WarAn', @value = N'1';
    EXEC (N'ALTER DATABASE SCOPED CONFIGURATION SET LEGACY_CARDINALITY_ESTIMATION = OFF;');
    SELECT 1;
END
ELSE IF EXISTS (SELECT 1 FROM sys.extended_properties WHERE class = 0 AND name = N'ETL_LegacyCE_WarAn')
    SELECT 2;
ELSE
    SELECT 0;"

        Select Case Convert.ToInt32(SqlSkalarAusfuehren(connStr, sql, "Legacy CE ausschalten"))
            Case 1
                Log("Legacy CE: war an - fuer den Lauf ausgeschaltet (SCR22 schaltet es am Ende wieder ein)")
            Case 2
                Log("Legacy CE: bereits aus, Vermerk aus frueherem Lauf vorhanden - SCR22 schaltet es am Ende wieder ein")
            Case Else
                Log("Legacy CE: aus - keine Aenderung noetig")
        End Select

    End Sub

    ' -----------------------------------------------------------------------
    ' MasterKeyPruefen - Stellt sicher, dass ein fuer PolyBase nutzbarer
    ' Datenbank-Master-Key existiert:
    '   1) kein Key                          -> anlegen
    '   2) automatisch oeffenbar (SMK)       -> unveraendert lassen
    '   3) mit dem Paket-Kennwort oeffenbar  -> an den Service Master Key koppeln
    '   4) sonst                             -> Abbruch mit Hinweis (kein Loeschen)
    ' -----------------------------------------------------------------------
    Private Sub MasterKeyPruefen(connStr As String)

        Dim kennwort As String = _credKennwort.Replace("'", "''")

        Dim vorhanden As Boolean = Convert.ToInt32(SqlSkalarAusfuehren(connStr,
"SELECT CASE WHEN EXISTS (SELECT 1 FROM sys.symmetric_keys WHERE name = '##MS_DatabaseMasterKey##') THEN 1 ELSE 0 END",
            "Master Key prüfen")) = 1

        ' 1) Kein Key -> anlegen und an den Service Master Key koppeln
        If Not vorhanden Then
            Log("Master Key: nicht vorhanden wird angelegt")
            ' Zertifikatsmodus: kein Oracle-Kennwort vorhanden -> Zufallskennwort.
            ' Der Key wird sofort an den Service Master Key gekoppelt und oeffnet
            ' sich danach automatisch; das Zufallskennwort wird nirgends gespeichert.
            Dim mkKennwort As String = kennwort
            If IstZertifikatsModus() Then
                mkKennwort = "Mk#" & Guid.NewGuid().ToString("N") & Guid.NewGuid().ToString("N").Substring(0, 8).ToUpper()
            End If
            SqlAusfuehren(connStr,
                "CREATE MASTER KEY ENCRYPTION BY PASSWORD = '" & mkKennwort & "';" &
                " ALTER MASTER KEY ADD ENCRYPTION BY SERVICE MASTER KEY;",
                "Master Key anlegen")
            Log("Master Key: erfolgreich angelegt und an Service Master Key gekoppelt")
            Return
        End If

        ' 2) Wird der Key automatisch ueber den Service Master Key geoeffnet,
        '    ist er fuer PolyBase nutzbar - unabhaengig vom Kennwort.
        Dim automatisch As Boolean = Convert.ToInt32(SqlSkalarAusfuehren(connStr,
            "SELECT CAST(is_master_key_encrypted_by_server AS int) FROM sys.databases WHERE name = DB_NAME();",
            "Master Key automatisch oeffenbar")) = 1
        If automatisch Then
            Log("Master Key: vorhanden und automatisch oeffenbar (Service Master Key) - keine Aenderung")
            Return
        End If

        ' 3) Zertifikatsmodus: kein Paket-Kennwort vorhanden -> Hinweis und Abbruch
        If IstZertifikatsModus() Then
            Throw New Exception("Master Key ist vorhanden, aber nicht automatisch oeffenbar (Service Master Key). " &
                "Im Zertifikatsmodus gibt es kein Oracle-Kennwort zum Oeffnen. Bitte einmalig manuell ausfuehren: " &
                "OPEN MASTER KEY DECRYPTION BY PASSWORD = '<bisheriges Kennwort>'; " &
                "ALTER MASTER KEY ADD ENCRYPTION BY SERVICE MASTER KEY; CLOSE MASTER KEY;")
        End If

        ' 3b) Mit dem Paket-Kennwort oeffnen und in derselben Sitzung koppeln
        Using conn As New SqlConnection(connStr)
            conn.Open()
            Try
                Using cmd As New SqlCommand(
                    "OPEN MASTER KEY DECRYPTION BY PASSWORD = '" & kennwort & "';" &
                    " ALTER MASTER KEY ADD ENCRYPTION BY SERVICE MASTER KEY;" &
                    " CLOSE MASTER KEY;", conn)
                    cmd.ExecuteNonQuery()
                End Using
                Log("Master Key: mit Paket-Kennwort geoeffnet und an Service Master Key gekoppelt")
                Return
            Catch ex As Exception
                Log("Master Key: weder automatisch noch mit dem Paket-Kennwort oeffenbar (" & ex.Message & ")")
            End Try
        End Using

        ' 4) Nicht oeffenbar: nichts loeschen (DIM nutzt denselben Master Key)
        Throw New Exception(MasterKeyHinweis())

    End Sub

    ' -----------------------------------------------------------------------
    ' MasterKeyHinweis - Meldung mit SQL zum manuellen Neuanlegen.
    ' -----------------------------------------------------------------------
    Private Function MasterKeyHinweis() As String
        Return "Master Key ist vorhanden, laesst sich aber weder automatisch noch mit dem " &
            "Oracle-Kennwort (BA::CredKennwort) oeffnen. Bitte pruefen, ob sich das Oracle-Kennwort " &
            "geaendert hat. Falls ja, folgendes SQL manuell in der Datenbank ausfuehren " &
            "(nur wenn kein DIM-/Fakten-Lauf aktiv ist) und den Lauf neu starten:" & vbCrLf &
"DECLARE @sql nvarchar(max) = N'';
SELECT @sql += N'DROP EXTERNAL TABLE ' + QUOTENAME(s.name) + N'.' + QUOTENAME(t.name) + N';'
FROM sys.external_tables t JOIN sys.schemas s ON s.schema_id = t.schema_id;
SELECT @sql += N'DROP EXTERNAL DATA SOURCE ' + QUOTENAME(name) + N';' FROM sys.external_data_sources;
SELECT @sql += N'DROP DATABASE SCOPED CREDENTIAL ' + QUOTENAME(name) + N';' FROM sys.database_scoped_credentials;
EXEC sp_executesql @sql;
DROP MASTER KEY;
CREATE MASTER KEY ENCRYPTION BY PASSWORD = '<Oracle-Kennwort>';
ALTER MASTER KEY ADD ENCRYPTION BY SERVICE MASTER KEY;"
    End Function

    ' -----------------------------------------------------------------------
    ' EigeneObjekteLoeschen - Loescht nur die eigenen PolyBase-Objekte:
    ' ext-Tabellen auf der eigenen Data Source, die Data Source und das
    ' Credential. Objekte von DIM bleiben unberuehrt.
    ' -----------------------------------------------------------------------
    Private Sub EigeneObjekteLoeschen(connStr As String)

        SqlAusfuehren(connStr,
"DECLARE @sql nvarchar(max) = N'';
SELECT @sql += N'DROP EXTERNAL TABLE ' + QUOTENAME(s.name) + N'.' + QUOTENAME(t.name) + N';'
FROM sys.external_tables t
JOIN sys.schemas s ON s.schema_id = t.schema_id
JOIN sys.external_data_sources ds ON ds.data_source_id = t.data_source_id
WHERE ds.name = N'" & _extSourceName & "';
EXEC sp_executesql @sql;
IF EXISTS (SELECT 1 FROM sys.external_data_sources WHERE name = N'" & _extSourceName & "')
   AND NOT EXISTS (SELECT 1 FROM sys.external_tables t
                   JOIN sys.external_data_sources ds ON ds.data_source_id = t.data_source_id
                   WHERE ds.name = N'" & _extSourceName & "')
    DROP EXTERNAL DATA SOURCE [" & _extSourceName & "];
IF EXISTS (SELECT 1 FROM sys.database_scoped_credentials WHERE name = N'" & _credName & "')
   AND NOT EXISTS (SELECT 1 FROM sys.external_data_sources ds
                   JOIN sys.database_scoped_credentials c ON c.credential_id = ds.credential_id
                   WHERE c.name = N'" & _credName & "')
    DROP DATABASE SCOPED CREDENTIAL [" & _credName & "];",
            "Eigene PolyBase-Objekte loeschen")

        ' Was noch uebrig ist, wird von anderen Objekten genutzt und bleibt erhalten
        Dim rest As Object = SqlSkalarAusfuehren(connStr,
"SELECT STRING_AGG(CAST(x AS nvarchar(max)), ', ') FROM (
    SELECT N'Data Source [' + ds.name + N']' AS x FROM sys.external_data_sources ds
    WHERE ds.name = N'" & _extSourceName & "'
    UNION ALL
    SELECT N'Credential [' + c.name + N']' FROM sys.database_scoped_credentials c
    WHERE c.name = N'" & _credName & "') r",
            "Eigene PolyBase-Objekte pruefen")
        If rest IsNot Nothing AndAlso rest IsNot DBNull.Value Then
            Log("WARNUNG: noch in Verwendung, bleibt erhalten: " & rest.ToString())
        Else
            Log("Eigene ext-Tabellen, Data Source [" & _extSourceName & "] und Credential [" & _credName & "] geloescht")
        End If

    End Sub

    ' -----------------------------------------------------------------------
    ' CredentialPruefen - Stellt sicher, dass das Database Scoped
    ' Credential existiert.
    ' -----------------------------------------------------------------------
    Private Sub CredentialPruefen(connStr As String)

        Dim sqlPruefen As String =
"SELECT COUNT(*) FROM sys.database_scoped_credentials
 WHERE  name = '" & _credName & "'"

        Dim vorhanden As Boolean =
            Convert.ToInt32(SqlSkalarAusfuehren(connStr, sqlPruefen, "Credential prüfen")) > 0

        ' Zertifikatsmodus: Platzhalter-SECRET (Oracle prueft nur das Zertifikat)
        Dim kennwort As String = If(IstZertifikatsModus(),
                                    MTLS_PLATZHALTER_SECRET,
                                    _credKennwort.Replace("'", "''"))

        If vorhanden Then
            ' Noch in Verwendung (siehe Schritt 3a) -> nur Kennwort aktualisieren
            Log("Credential [" & _credName & "]: vorhanden - Kennwort wird aktualisiert")
            SqlAusfuehren(connStr,
"ALTER DATABASE SCOPED CREDENTIAL [" & _credName & "]
 WITH IDENTITY = '" & _credBenutzer & "',
      SECRET   = '" & kennwort & "';", "Credential aktualisieren")
            Return
        End If

        Log("Credential [" & _credName & "]: nicht vorhanden wird angelegt")

        Dim sqlErstellen As String =
"CREATE DATABASE SCOPED CREDENTIAL [" & _credName & "]
 WITH IDENTITY = '" & _credBenutzer & "',
      SECRET   = '" & kennwort & "';"
        SqlAusfuehren(connStr, sqlErstellen, "Credential anlegen")
        Log("Credential [" & _credName & "]: erfolgreich angelegt ")

    End Sub

    ' -----------------------------------------------------------------------
    ' ExtDataSourcePruefen - Stellt sicher, dass die External Data Source
    ' existiert.
    ' -----------------------------------------------------------------------
    Private Sub ExtDataSourcePruefen(connStr As String)

        Dim sqlPruefen As String =
"SELECT COUNT(*) FROM sys.external_data_sources
 WHERE  name = '" & _extSourceName & "'"

        Dim vorhanden As Boolean =
            Convert.ToInt32(SqlSkalarAusfuehren(connStr, sqlPruefen, "Data Source prüfen")) > 0

        If vorhanden Then
            Dim ort As Object = SqlSkalarAusfuehren(connStr,
                "SELECT location FROM sys.external_data_sources WHERE name = '" & _extSourceName & "'",
                "Data Source Ort")
            If ort IsNot Nothing AndAlso ort IsNot DBNull.Value AndAlso
               Not String.Equals(ort.ToString(), _extSourceLocation, StringComparison.OrdinalIgnoreCase) Then
                Log("WARNUNG: External Data Source [" & _extSourceName & "] zeigt auf " & ort.ToString() &
                    " statt " & _extSourceLocation)
            End If
            ' Passt die Anmeldeart der vorhandenen Data Source zum aktuellen Modus?
            Dim optionen As Object = SqlSkalarAusfuehren(connStr,
                "SELECT connection_options FROM sys.external_data_sources WHERE name = '" & _extSourceName & "'",
                "Data Source Optionen")
            Dim hatZertifikat As Boolean = optionen IsNot Nothing AndAlso optionen IsNot DBNull.Value AndAlso
                optionen.ToString().IndexOf("AuthenticationMethod=11", StringComparison.OrdinalIgnoreCase) >= 0
            If hatZertifikat <> IstZertifikatsModus() Then
                Log("WARNUNG: External Data Source [" & _extSourceName & "] ist noch fuer " &
                    If(hatZertifikat, "ZERTIFIKAT", "KENNWORT") & " angelegt, der Lauf nutzt " &
                    If(IstZertifikatsModus(), "ZERTIFIKAT", "KENNWORT") &
                    " - sie wird noch von anderen ext-Tabellen verwendet und bleibt erhalten")
            End If
            Log("External Data Source [" & _extSourceName & "]: vorhanden - bleibt erhalten")
            Return
        End If

        Log("External Data Source [" & _extSourceName & "]: nicht vorhanden wird angelegt")

        Dim sqlErstellen As String =
"CREATE EXTERNAL DATA SOURCE [" & _extSourceName & "]
 WITH (
     LOCATION   = N'" & _extSourceLocation & "',
     CREDENTIAL = [" & _credName & "],
     CONNECTION_OPTIONS = '" & VerbindungsOptionen() & "'
 );"
        SqlAusfuehren(connStr, sqlErstellen, "Data Source anlegen")
        Log("External Data Source [" & _extSourceName & "]: erfolgreich angelegt ")

    End Sub

    ' -----------------------------------------------------------------------
    ' VerbindungsOptionen - Liefert CONNECTION_OPTIONS der Data Source.
    '   Kennwortmodus   : nur LoginTimeout (wie bisher)
    '   Zertifikatsmodus: TLS mit Client-Zertifikat aus dem Wallet (getestet
    '                     21.12.2026, Test 5 V1). EncryptionLevel=0 schaltet die
    '                     Oracle-Netzverschluesselung (ANO) ab - sonst haengt die
    '                     Anmeldung ueber TCPS (entspricht
    '                     IGNORE_ANO_ENCRYPTION_FOR_TCPS=TRUE beim Oracle-Client).
    ' -----------------------------------------------------------------------
    Private Function VerbindungsOptionen() As String

        Dim opt As String = "LoginTimeout=" & _extLoginTimeout
        If Not IstZertifikatsModus() Then Return opt

        ' Hostname aus oracle://host:port -> fuer die Pruefung des Serverzertifikats
        Dim host As String = _extSourceLocation
        Dim pos As Integer = host.IndexOf("://", StringComparison.Ordinal)
        If pos >= 0 Then host = host.Substring(pos + 3)
        host = host.Split(":"c)(0).Split("/"c)(0)

        ' Dienstname = erstes Segment aus BA::ExtTableLocation (z. B. ISTAT)
        Dim dienst As String = _extTabDDLLocation.Split("."c)(0).Trim("["c, "]"c).ToUpper()

        Dim wallet As String = _walletPfad.Replace("'", "''")

        opt &= ";ServiceName=" & dienst &
               ";EncryptionMethod=1" &
               ";AuthenticationMethod=11" &
               ";Keystore=" & wallet &
               ";Truststore=" & wallet &
               ";ValidateServerCertificate=1" &
               ";HostNameInCertificate=" & host &
               ";EncryptionLevel=0"

        Log("  Verbindungsoptionen (Zertifikat): " & opt)
        Return opt

    End Function

    ' -----------------------------------------------------------------------
    ' SchemaPruefen - Stellt sicher, dass das ext-Schema existiert.
    ' -----------------------------------------------------------------------
    Private Sub SchemaPruefen(connStr As String)

        Dim sqlPruefen As String =
"SELECT COUNT(*) FROM sys.schemas
 WHERE  name = '" & _extTabSchema & "'"

        Dim vorhanden As Boolean =
            Convert.ToInt32(SqlSkalarAusfuehren(connStr, sqlPruefen, "Schema prüfen")) > 0

        If vorhanden Then
            Log("Schema [" & _extTabSchema & "]: bereits vorhanden uebersprungen ")
            Return
        End If

        Log("Schema [" & _extTabSchema & "]: nicht vorhanden wird angelegt")
        SqlAusfuehren(connStr, "CREATE SCHEMA [" & _extTabSchema & "];", "Schema anlegen")
        Log("Schema [" & _extTabSchema & "]: erfolgreich angelegt ")

    End Sub

    ' -----------------------------------------------------------------------
    ' ExtDDLTabellePruefen - Stellt sicher, dass die externe DDL-Tabelle
    ' existiert.
    ' -----------------------------------------------------------------------
    Private Sub ExtDDLTabellePruefen(connStr As String)

        Dim vollName As String = _extTabSchema & "." & _extTabDDLName

        Dim sqlPruefen As String =
"SELECT COUNT(*) FROM sys.external_tables
 WHERE  schema_id = SCHEMA_ID('" & _extTabSchema & "')
 AND    name      = '" & _extTabDDLName & "'"

        Dim vorhanden As Boolean =
            Convert.ToInt32(SqlSkalarAusfuehren(connStr, sqlPruefen, "DDL-Tabelle prüfen")) > 0

        If vorhanden Then
            Log("Externe DDL-Tabelle [" & vollName & "]: vorhanden - bleibt erhalten")
            Return
        End If

        Log("Externe DDL-Tabelle [" & vollName & "]: nicht vorhanden wird angelegt")

        Dim sqlErstellen As String =
"CREATE EXTERNAL TABLE " & vollName & "
(
    THMNAME    NVARCHAR(128) COLLATE Latin1_General_100_CS_AS_SC_UTF8,
    TABNAME    NVARCHAR(128) COLLATE Latin1_General_100_CS_AS_SC_UTF8,
    COLNAME    NVARCHAR(128) COLLATE Latin1_General_100_CS_AS_SC_UTF8,
    COLNO      SMALLINT,
    IS_NULLABLE TINYINT,
    COLLENGTH  SMALLINT,
    PRECISION  SMALLINT,
    SCALE      SMALLINT,
    TYPNAME    NVARCHAR(128) COLLATE Latin1_General_100_CS_AS_SC_UTF8
)
WITH (
    DATA_SOURCE = [" & _extSourceName & "],
    LOCATION    = '" & _extTabDDLLocation & "'
);"

        SqlAusfuehren(connStr, sqlErstellen, "DDL-Tabelle anlegen")
        Log("Externe DDL-Tabelle [" & vollName & "]: erfolgreich angelegt ")

    End Sub

    ' -----------------------------------------------------------------------
    ' ExtPartitionInfoTabellePruefen - Legt die externe Partitionssicht-
    ' Tabelle <ext>.v_partition_info an. Eine vorhandene Tabelle wird immer
    ' geloescht und neu erstellt, damit Schemaaenderungen (z. B. Collation)
    ' stets uebernommen werden. Diese Sicht liefert die Oracle-
    ' Partitionsmetadaten (HIGH_VALUE etc.), aus denen SCR11 die zu
    ' ladenden Partitionswerte ermittelt.
    '   DATA_SOURCE : BA::ExtSourceName        (z. B. Oracle-istat)
    '   LOCATION    : <ENV>.<BA::partition_schema>.V_PARTITION_INFO
    '                 ENV = erstes Segment aus BA::ExtTableLocation (z. B. ISTAT)
    ' -----------------------------------------------------------------------
    Private Sub ExtPartitionInfoTabellePruefen(connStr As String)

        Dim partInfoName As String = "v_partition_info"
        Dim vollName As String = _extTabSchema & ".[" & partInfoName & "]"

        Dim sqlDrop As String =
"IF EXISTS (SELECT 1 FROM sys.external_tables
            WHERE schema_id = SCHEMA_ID('" & _extTabSchema & "')
            AND   name      = '" & partInfoName & "')
    DROP EXTERNAL TABLE " & vollName & ";"

        SqlAusfuehren(connStr, sqlDrop, "Partitionssicht loeschen")
        Log("Externe Partitionssicht [" & vollName & "]: geloescht (falls vorhanden) wird neu angelegt")

        ' Oracle-Umgebung (z. B. ISTAT) aus BA::ExtTableLocation ableiten
        Dim oracleEnvironment As String = _extTabDDLLocation.Split("."c)(0).ToUpper()
        Dim location As String = oracleEnvironment & "." & _partitionSchema.ToUpper() & ".V_PARTITION_INFO"

        Log("  Oracle Location: " & location)

        Dim sqlErstellen As String =
"CREATE EXTERNAL TABLE " & vollName & "
(
    OWNER                 VARCHAR(512)  COLLATE Latin1_General_100_CS_AS_SC_UTF8 NULL,
    TABLE_NAME            VARCHAR(512)  COLLATE Latin1_General_100_CS_AS_SC_UTF8 NULL,
    PARTITIONING_TYPE     VARCHAR(120)  COLLATE Latin1_General_100_CS_AS_SC_UTF8 NULL,
    SUBPARTITIONING_TYPE  VARCHAR(120)  COLLATE Latin1_General_100_CS_AS_SC_UTF8 NULL,
    PARTITION_KEY         VARCHAR(4000) COLLATE Latin1_General_100_CS_AS_SC_UTF8 NULL,
    PARTITION_POSITION    FLOAT         NULL,
    PARTITION_NAME        VARCHAR(512)  COLLATE Latin1_General_100_CS_AS_SC_UTF8 NULL,
    HIGH_VALUE            VARCHAR(4000) COLLATE Latin1_General_100_CS_AS_SC_UTF8 NULL
)
WITH (
    DATA_SOURCE = [" & _extSourceName & "],
    LOCATION    = N'" & location & "'
);"

        SqlAusfuehren(connStr, sqlErstellen, "Partitionssicht anlegen")
        Log("Externe Partitionssicht [" & vollName & "]: erfolgreich angelegt ")

    End Sub

    ' -----------------------------------------------------------------------
    ' ExtAbhaengigkeitenPruefen - Legt <ext>.all_dependencies neu an
    ' (Oracle ALL_DEPENDENCIES). SCR11 findet damit die Basistabellen
    ' einer View. Fehler sind nicht kritisch (SCR11 nutzt dann DISTINCT).
    ' -----------------------------------------------------------------------
    Private Sub ExtAbhaengigkeitenPruefen(connStr As String)

        Dim vollName As String = _extTabSchema & ".[all_dependencies]"
        Dim oracleEnvironment As String = _extTabDDLLocation.Split("."c)(0).ToUpper()
        Dim location As String = oracleEnvironment & ".SYS.ALL_DEPENDENCIES"

        Try
            SqlAusfuehren(connStr,
"IF EXISTS (SELECT 1 FROM sys.external_tables
            WHERE schema_id = SCHEMA_ID('" & _extTabSchema & "')
            AND   name      = 'all_dependencies')
    DROP EXTERNAL TABLE " & vollName & ";", "Abhaengigkeiten loeschen")

            SqlAusfuehren(connStr,
"CREATE EXTERNAL TABLE " & vollName & "
(
    OWNER                VARCHAR(512) COLLATE Latin1_General_100_CS_AS_SC_UTF8 NULL,
    NAME                 VARCHAR(512) COLLATE Latin1_General_100_CS_AS_SC_UTF8 NULL,
    TYPE                 VARCHAR(80)  COLLATE Latin1_General_100_CS_AS_SC_UTF8 NULL,
    REFERENCED_OWNER     VARCHAR(512) COLLATE Latin1_General_100_CS_AS_SC_UTF8 NULL,
    REFERENCED_NAME      VARCHAR(512) COLLATE Latin1_General_100_CS_AS_SC_UTF8 NULL,
    REFERENCED_TYPE      VARCHAR(80)  COLLATE Latin1_General_100_CS_AS_SC_UTF8 NULL,
    REFERENCED_LINK_NAME VARCHAR(512) COLLATE Latin1_General_100_CS_AS_SC_UTF8 NULL,
    DEPENDENCY_TYPE      VARCHAR(16)  COLLATE Latin1_General_100_CS_AS_SC_UTF8 NULL
)
WITH (
    DATA_SOURCE = [" & _extSourceName & "],
    LOCATION    = N'" & location & "'
);", "Abhaengigkeiten anlegen")

            Log("Externe Abhaengigkeiten [" & vollName & "]: angelegt (" & location & ")")
        Catch ex As Exception
            Log("WARNUNG: Externe Abhaengigkeiten [" & vollName & "] nicht angelegt: " & ex.Message)
        End Try

    End Sub

    ' -----------------------------------------------------------------------
    ' OhneKennwort - Ersetzt das Kennwort fuer das Protokoll durch ***.
    ' -----------------------------------------------------------------------
    Private Function OhneKennwort(sql As String) As String
        If String.IsNullOrEmpty(_credKennwort) Then Return sql
        Return sql.Replace(_credKennwort.Replace("'", "''"), "***").Replace(_credKennwort, "***")
    End Function

    ' -----------------------------------------------------------------------
    ' SqlAusfuehren - Fuehrt eine SQL-Anweisung (Non-Query) mit
    ' Wiederholung aus; protokolliert Warnung und vollstaendiges
    ' SQL-Statement bei Fehlern.
    ' -----------------------------------------------------------------------
    Private Function SqlAusfuehren(connStr As String,
                                   sql As String,
                                   beschreibung As String) As Integer
        Dim versuch As Integer = 0
        Dim letzterFehler As Exception = Nothing

        While versuch < MAX_VERSUCHE
            versuch += 1
            Try
                Using conn As New SqlConnection(connStr)
                    conn.Open()
                    Using cmd As New SqlCommand(sql, conn)
                        cmd.CommandTimeout = 0
                        Return cmd.ExecuteNonQuery()
                    End Using
                End Using
            Catch ex As Exception
                letzterFehler = ex
                Log(String.Format("WARNUNG [{0}] Versuch {1}/{2}: {3}",
                    beschreibung, versuch, MAX_VERSUCHE, ex.Message))
                If versuch = 1 Then Log("SQL Statement [" & beschreibung & "]: " & OhneKennwort(sql))
                If versuch < MAX_VERSUCHE Then
                    System.Threading.Thread.Sleep(WARTE_SEK * 1000)
                End If
            End Try
        End While

        Throw New Exception(String.Format(
            "[{0}] fehlgeschlagen nach {1} Versuchen: {2}",
            beschreibung, MAX_VERSUCHE,
            If(letzterFehler IsNot Nothing, letzterFehler.Message, "Unbekannt")))
    End Function

    ' -----------------------------------------------------------------------
    ' SqlSkalarAusfuehren - Fuehrt eine skalare SQL-Abfrage mit
    ' Wiederholung aus.
    ' -----------------------------------------------------------------------
    Private Function SqlSkalarAusfuehren(connStr As String,
                                         sql As String,
                                         beschreibung As String) As Object
        Dim versuch As Integer = 0
        Dim letzterFehler As Exception = Nothing

        While versuch < MAX_VERSUCHE
            versuch += 1
            Try
                Using conn As New SqlConnection(connStr)
                    conn.Open()
                    Using cmd As New SqlCommand(sql, conn)
                        cmd.CommandTimeout = 0
                        Return cmd.ExecuteScalar()
                    End Using
                End Using
            Catch ex As Exception
                letzterFehler = ex
                Log(String.Format("WARNUNG [{0}] Versuch {1}/{2}: {3}",
                    beschreibung, versuch, MAX_VERSUCHE, ex.Message))
                If versuch < MAX_VERSUCHE Then
                    System.Threading.Thread.Sleep(WARTE_SEK * 1000)
                End If
            End Try
        End While

        Throw New Exception(String.Format(
            "[{0}] fehlgeschlagen nach {1} Versuchen: {2}",
            beschreibung, MAX_VERSUCHE,
            If(letzterFehler IsNot Nothing, letzterFehler.Message, "Unbekannt")))
    End Function

    ' -----------------------------------------------------------------------
    ' HoleVerbindungszeichenfolge - Liefert den Connection String des
    ' Paket-Verbindungsmanagers.
    ' -----------------------------------------------------------------------
    Private Function HoleVerbindungszeichenfolge() As String
        Return Dts.Connections(CONN_NAME).ConnectionString
    End Function

    ' -----------------------------------------------------------------------
    ' Log - Schreibt eine Informationsmeldung in das SSIS-Protokoll
    ' (FireInformation).
    ' -----------------------------------------------------------------------
    Private Sub Log(nachricht As String)
        Dim fireAgain As Boolean = False
        Dts.Events.FireInformation(0, SKRIPT_NAME, nachricht, "", 0, fireAgain)
    End Sub

    ' -----------------------------------------------------------------------
    ' LogFehler - Schreibt eine Fehlermeldung in das SSIS-Protokoll
    ' (FireError).
    ' -----------------------------------------------------------------------
    Private Sub LogFehler(nachricht As String)
        Dts.Events.FireError(0, SKRIPT_NAME, nachricht, "", 0)
    End Sub

    ' -----------------------------------------------------------------------
    ' ScriptResults - SSIS-Task-Ergebniscodes.
    ' -----------------------------------------------------------------------
    Public Enum ScriptResults
        Success = DTSExecResult.Success
        Failure = DTSExecResult.Failure
    End Enum

End Class
