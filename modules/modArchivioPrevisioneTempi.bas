Attribute VB_Name = "modArchivioPrevisioneTempi"
Option Compare Database
Option Explicit

Private Const ERR_PT As Long = vbObjectError + 945
Private Const SNAPSHOT_DAO As Long = 4
Private Const DYNASET_DAO As Long = 2
Private Const FAIL_ON_ERROR As Long = 128

Public Function PTTavoleArchivio() As Variant
    PTTavoleArchivio = Array("PTPause", "PTSequenza", "PTPosizioni")
End Function

Public Function PTTavolaPresente(ByVal db As Object, ByVal Nome As String) As Boolean
    Dim t As Object
    For Each t In db.TableDefs
        If StrComp(t.Name, Nome, vbTextCompare) = 0 Then
            PTTavolaPresente = True
            Exit Function
        End If
    Next t
End Function

Public Sub PTAllineaArchivio(ByVal db As Object)
    If Not PTTavolaPresente(db, "PTPause") Then
        db.Execute "CREATE TABLE PTPause (IdPausa COUNTER CONSTRAINT PK_PTPause PRIMARY KEY, " & _
            "IdManifestazione LONG NOT NULL, Turno LONG NOT NULL, IdGara LONG NOT NULL, PosizioneGara LONG NOT NULL, " & _
            "Descrizione TEXT(120) NOT NULL, DurataSec LONG NOT NULL, FineFissa DATETIME)", FAIL_ON_ERROR
        db.Execute "CREATE INDEX IX_PTPauseTurno ON PTPause (IdManifestazione, Turno)", FAIL_ON_ERROR
    End If
    If Not PTTavolaPresente(db, "PTSequenza") Then
        db.Execute "CREATE TABLE PTSequenza (IdManifestazione LONG NOT NULL, Turno LONG NOT NULL, " & _
            "Ordine LONG NOT NULL, SerieCrono LONG, IdPausa LONG, Tipo TEXT(8) NOT NULL, Voce TEXT(255), " & _
            "InizioPrevisto DATETIME, FinePrevista DATETIME, DurataSec LONG, Nota TEXT(120), " & _
            "CONSTRAINT PK_PTSequenza PRIMARY KEY (IdManifestazione, Turno, Ordine))", FAIL_ON_ERROR
    End If
    If Not PTTavolaPresente(db, "PTPosizioni") Then
        db.Execute "CREATE TABLE PTPosizioni (IdManifestazione LONG NOT NULL, Turno LONG NOT NULL, " & _
            "IdGara LONG NOT NULL, PosizioneGara LONG NOT NULL, SerieCrono LONG NOT NULL, " & _
            "CONSTRAINT PK_PTPosizioni PRIMARY KEY (IdManifestazione, Turno, IdGara, PosizioneGara))", FAIL_ON_ERROR
    End If
End Sub

Public Sub PTAllineaModello(ByVal db As Object)
    If Not PTTavolaPresente(db, "PTExportManifestazione") Then _
        db.Execute "CREATE TABLE PTExportManifestazione (IdManifestazione LONG PRIMARY KEY, Formato LONG NOT NULL)", FAIL_ON_ERROR
End Sub

Public Sub PTEsportaArchivio(ByVal Percorso As String, ByVal idManifestazione As Long)
    Dim ws As Object, db As Object, archivio As Object, destinazione As Object, transazione As Boolean
    Dim Numero As Long, dettaglio As String
    On Error GoTo errore
    Set ws = DBEngine.Workspaces(0)
    Set db = CurrentDb
    If idManifestazione <= 0 Then Err.Raise ERR_PT, , "Manifestazione di esportazione non valida."
    Set archivio = PTOpenBackend(db, ws)
    Set destinazione = ws.OpenDatabase(Percorso)
    PTVerificaArchivio archivio
    PTVerificaArchivio destinazione
    ws.BeginTrans
    transazione = True
    PTCopiaManifestazione archivio, destinazione, idManifestazione, idManifestazione, Nothing
    destinazione.Execute "DELETE FROM PTExportManifestazione", FAIL_ON_ERROR
    destinazione.Execute "INSERT INTO PTExportManifestazione (IdManifestazione, Formato) VALUES (" & _
        idManifestazione & ",1)", FAIL_ON_ERROR
    ws.CommitTrans
    transazione = False
    destinazione.Close
    archivio.Close
    Exit Sub
errore:
    Numero = Err.Number
    dettaglio = Err.Description
    On Error Resume Next
    If transazione Then ws.Rollback
    If Not destinazione Is Nothing Then destinazione.Close
    If Not archivio Is Nothing Then archivio.Close
    On Error GoTo 0
    Err.Raise Numero, "Esportazione previsione tempi", dettaglio
End Sub

Public Sub PTImportaArchivio(ByVal Percorso As String)
    Dim ws As Object, db As Object, archivio As Object, origine As Object, r As Object, gare As Object
    Dim transazione As Boolean
    Dim idDestinazione As Long, idOrigine As Long, chiave As String, Numero As Long, dettaglio As String
    On Error GoTo errore
    Set ws = DBEngine.Workspaces(0)
    Set db = CurrentDb
    Set origine = ws.OpenDatabase(Percorso, False, True)
    If Not PTTavolaPresente(origine, "PTExportManifestazione") Then
        origine.Close
        Exit Sub
    End If
    Set r = origine.OpenRecordset("SELECT IdManifestazione, Formato FROM PTExportManifestazione", SNAPSHOT_DAO)
    If r.EOF Then
        r.Close
        origine.Close
        Exit Sub
    End If
    idOrigine = CLng(r!idManifestazione.Value)
    If r!formato.Value <> 1 Or idOrigine <= 0 Then Err.Raise ERR_PT, , "Formato di previsione incompatibile."
    r.MoveNext
    If Not r.EOF Then Err.Raise ERR_PT, , "Il file contiene più manifestazioni di previsione."
    r.Close
    Set r = Nothing
    PTVerificaArchivio origine
    Set archivio = PTOpenBackend(db, ws)
    PTVerificaArchivio archivio

    Set r = db.OpenRecordset("SELECT [IdLocalità] FROM [LocalitàImp]", SNAPSHOT_DAO)
    If r.EOF Then Err.Raise ERR_PT, , "Manifestazione importata assente."
    idDestinazione = CLng(r!IdLocalità.Value)
    r.MoveNext
    If Not r.EOF Or idDestinazione <= 0 Then Err.Raise ERR_PT, , "Manifestazione di destinazione non univoca."
    r.Close
    Set gare = CreateObject("Scripting.Dictionary")
    Set r = db.OpenRecordset("SELECT G.[IdGaraLocalitàOld], G.[IdGaraLocalità], G.Turno " & _
        "FROM [GareLocalità] AS G INNER JOIN [GareLocalitàImp] AS I ON G.[IdGaraLocalità]=I.[IdGaraLocalità] " & _
        "WHERE G.[IdLocalità]=" & idDestinazione & " AND G.[IdGaraLocalitàOld]>0", SNAPSHOT_DAO)
    Do Until r.EOF
        chiave = r!Turno.Value & ":" & r!IdGaraLocalitàOld.Value
        If gare.Exists(chiave) Then Err.Raise ERR_PT, , "Identificativo gara di origine non univoco: " & chiave
        gare.Add chiave, CLng(r!IdGaraLocalità.Value)
        r.MoveNext
    Loop
    r.Close
    Set r = Nothing

    ws.BeginTrans
    transazione = True
    PTCopiaManifestazione origine, archivio, idOrigine, idDestinazione, gare
    ws.CommitTrans
    transazione = False
    archivio.Close
    origine.Close
    Exit Sub
errore:
    Numero = Err.Number
    dettaglio = Err.Description
    On Error Resume Next
    If Not r Is Nothing Then r.Close
    If transazione Then ws.Rollback
    If Not archivio Is Nothing Then archivio.Close
    If Not origine Is Nothing Then origine.Close
    On Error GoTo 0
    Err.Raise Numero, "Importazione previsione tempi", dettaglio
End Sub

Private Function PTOpenBackend(ByVal db As Object, ByVal ws As Object) As Object
    Dim c As String
    c = db.TableDefs("GareLocalità").Connect
    If StrComp(Left$(c, 10), ";DATABASE=", vbTextCompare) <> 0 Then _
        Err.Raise ERR_PT, , "GareLocalità non è collegata a un backend Access."
    Set PTOpenBackend = ws.OpenDatabase(Mid$(c, 11))
End Function

Private Sub PTVerificaArchivio(ByVal db As Object)
    Dim Nome As Variant
    For Each Nome In PTTavoleArchivio()
        If Not PTTavolaPresente(db, CStr(Nome)) Then _
            Err.Raise ERR_PT, , "Tabella " & Nome & " mancante in " & db.Name & "."
    Next Nome
End Sub

Private Sub PTCopiaManifestazione(ByVal origine As Object, ByVal destinazione As Object, _
        ByVal idOrigine As Long, ByVal idDestinazione As Long, ByVal gare As Object)
    Dim Nome As Variant, r As Object, nuovo As Object, f As Object, pause As Object
    Dim chiave As String, valore As Variant, filtro As String
    If StrComp(origine.Name, destinazione.Name, vbTextCompare) = 0 Then _
        Err.Raise ERR_PT, , "Il file di trasferimento coincide con il backend."
    filtro = " WHERE IdManifestazione=" & idDestinazione
    destinazione.Execute "DELETE FROM PTSequenza" & filtro, FAIL_ON_ERROR
    destinazione.Execute "DELETE FROM PTPosizioni" & filtro, FAIL_ON_ERROR
    destinazione.Execute "DELETE FROM PTPause" & filtro, FAIL_ON_ERROR
    Set pause = CreateObject("Scripting.Dictionary")
    For Each Nome In PTTavoleArchivio()
        filtro = " WHERE IdManifestazione=" & idOrigine
        If Nome = "PTPause" Then filtro = filtro & " ORDER BY IdPausa"
        Set r = origine.OpenRecordset("SELECT * FROM [" & Nome & "]" & filtro, SNAPSHOT_DAO)
        If Not r.EOF Then Set nuovo = destinazione.OpenRecordset(CStr(Nome), DYNASET_DAO)
        Do Until r.EOF
            nuovo.AddNew
            For Each f In r.Fields
                valore = f.Value
                Select Case f.Name
                    Case "IdManifestazione": valore = idDestinazione
                    Case "IdGara"
                        If Not gare Is Nothing Then
                            chiave = r!Turno.Value & ":" & valore
                            If Not gare.Exists(chiave) Then _
                                Err.Raise ERR_PT, , "Gara di previsione priva di corrispondenza: " & chiave
                            valore = gare(chiave)
                        End If
                    Case "IdPausa"
                        If Nome = "PTPause" Then GoTo CampoSuccessivo
                        If Nz(valore, 0) > 0 Then
                            chiave = r!Turno.Value & ":" & valore
                            If Not pause.Exists(chiave) Then _
                                Err.Raise ERR_PT, , "Pausa di previsione priva di corrispondenza: " & chiave
                            valore = pause(chiave)
                        End If
                End Select
                nuovo.Fields(f.Name).Value = valore
CampoSuccessivo:
            Next f
            nuovo.Update
            If Nome = "PTPause" Then
                nuovo.Bookmark = nuovo.LastModified
                pause.Add r!Turno.Value & ":" & r!idPausa.Value, CLng(nuovo!idPausa.Value)
            End If
            r.MoveNext
        Loop
        If Not nuovo Is Nothing Then nuovo.Close
        Set nuovo = Nothing
        r.Close
    Next Nome
End Sub
