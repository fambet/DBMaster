Attribute VB_Name = "modPrevisioneTempi"
Option Compare Database
Option Explicit

Private Const NomeMaschera As String = "frmPrevisioneTempi"
Private Const TabPause As String = "PTPause"
Private Const TabSequenza As String = "PTSequenza"
Private Const TabPosizioni As String = "PTPosizioni"
Private Const SnapshotDAO As Long = 4
Private Const DynasetDAO As Long = 2
Private Const FailOnError As Long = 128

Public Function PTFonteSerieSQL() As String
    PTFonteSerieSQL = PTSorgente("MeetingIscrizioni") & " UNION ALL " & PTSorgente("Staffette") & ";"
End Function

Private Function PTSorgente(ByVal TABELLA As String) As String
    Dim Tempo As String
    Tempo = "(CLng(Nz(R.[Min],0))*60+Nz(R.[Sec],0))"
    PTSorgente = "SELECT G.[IdLocalità] AS IdManifestazione, G.Turno, R.SerieCrono, " & _
        "G.[IdGaraLocalità] AS IdGara, G.GaraNum, G.IdGara AS CodGara, " & _
        "Max(" & Tempo & ") AS NuotoSec, " & _
        "Max(" & Tempo & "*100+Nz(R.[Cent],0)) AS TempoCentesimi, " & _
        "IIf(Nz(G.intervalloGara,0)=0,Nz(L.Intervallo,0),G.intervalloGara) AS IntervalloSec " & _
        "FROM ([GareLocalità] AS G INNER JOIN [" & TABELLA & "] AS R " & _
        "ON G.[IdGaraLocalità]=R.[IdGaraLocalità]) INNER JOIN [Località] AS L " & _
        "ON G.[IdLocalità]=L.[IdLocalità] " & _
        "WHERE R.SerieCrono>0 AND G.Livello IN ('B','D','S','F') " & _
        "GROUP BY G.[IdLocalità], G.Turno, R.SerieCrono, G.[IdGaraLocalità], G.GaraNum, G.IdGara, " & _
        "G.intervalloGara, L.Intervallo"
End Function

Private Function PTBackend(ByVal db As Object, ByVal ws As Object) As Object
    Dim collegamento As String
    collegamento = db.TableDefs("GareLocalità").Connect
    If Len(collegamento) = 0 Then
        Set PTBackend = db
    Else
        If StrComp(Left$(collegamento, 10), ";DATABASE=", vbTextCompare) <> 0 Then
            Err.Raise vbObjectError + 610, , "Il collegamento di GareLocalità non è un file Access."
        End If
        Set PTBackend = ws.OpenDatabase(mID$(collegamento, 11))
    End If
End Function

Private Function PTPausePresenti(ByVal db As Object) As Boolean
    Dim TABELLA As Object
    For Each TABELLA In db.TableDefs
        If StrComp(TABELLA.Name, TabPause, vbTextCompare) = 0 Then
            PTPausePresenti = True
            Exit Function
        End If
    Next TABELLA
End Function

Private Sub PTCreaArchivioPause(ByVal db As Object)
    If PTPausePresenti(db) Then Exit Sub
    db.Execute "CREATE TABLE PTPause (IdPausa COUNTER CONSTRAINT PK_PTPause PRIMARY KEY, " & _
        "IdManifestazione LONG NOT NULL, Turno LONG NOT NULL, IdGara LONG NOT NULL, " & _
        "PosizioneGara LONG NOT NULL, Descrizione TEXT(120) NOT NULL, " & _
        "DurataSec LONG NOT NULL, FineFissa DATETIME)", FailOnError
    db.Execute "CREATE INDEX IX_PTPauseTurno ON PTPause (IdManifestazione, Turno)", FailOnError
End Sub

Private Function PTFiltro(ByVal IdManifestazione As Long, ByVal Turno As Long) As String
    PTFiltro = "IdManifestazione=" & IdManifestazione & " AND Turno=" & Turno
End Function

Private Function PTGareJoinSQL() As String
    PTGareJoinSQL = "(([GareLocalità] AS G " & _
        "LEFT JOIN [Distanze] AS D ON G.[IdGara]=D.[IdGara]) " & _
        "LEFT JOIN [DescSesso] AS X ON G.[Sesso]=X.[Sesso]) " & _
        "LEFT JOIN [DescCategorie] AS C ON G.[Categoria]=C.[Categoria]"
End Function

Private Function PTVoceGaraSQL() As String
    Dim Sesso As String, Categoria As String
    Sesso = "Trim(Nz(X.[Desc],IIf(UCase(Nz(G.[Sesso],''))='Z','Mista',Nz(G.[Sesso],''))))"
    Categoria = "Trim(Nz(C.[DescCategoria],Nz(G.[Categoria],'')))"
    PTVoceGaraSQL = "Nz(G.[GaraNum],'?') & IIf(" & Sesso & "='','',' ' & " & Sesso & ") & " & _
        "IIf(" & Categoria & " IN ('','-----','*'),'',' / ' & " & Categoria & ") & " & _
        "' - ' & Nz(D.[Descrizione],Nz(G.[IdGara],''))"
End Function

Private Function PTDescrizioniGare(ByVal db As Object, ByVal IdManifestazione As Long, _
        ByVal Turno As Long) As Object
    Dim gare As Object, descrizioni As Object
    Set descrizioni = CreateObject("Scripting.Dictionary")
    Set gare = db.OpenRecordset("SELECT G.[IdGaraLocalità], " & PTVoceGaraSQL() & _
        " AS VoceGara FROM " & PTGareJoinSQL() & _
        " WHERE G.[IdLocalità]=" & IdManifestazione & " AND G.[Turno]=" & Turno, SnapshotDAO)
    Do Until gare.EOF
        descrizioni.Add CLng(gare.Fields("IdGaraLocalità").Value), CStr(gare.Fields("VoceGara").Value)
        gare.MoveNext
    Loop
    gare.Close
    Set PTDescrizioniGare = descrizioni
End Function

Public Sub PTAggiornaPrevisione(ByVal IdManifestazione As Long, Optional ByVal Turno As Variant)
    Dim turni As Object, db As Object
    Set db = CurrentDb
    If IsMissing(Turno) Then
        Set turni = db.OpenRecordset("SELECT DISTINCT Turno FROM [LocalitàTurni] WHERE " & _
            "[IdLocalità]=" & IdManifestazione & " AND Turno Is Not Null ORDER BY Turno", SnapshotDAO)
        Do Until turni.EOF
            PTApplica IdManifestazione, CLng(turni!Turno)
            turni.MoveNext
        Loop
        turni.Close
    Else
        PTApplica IdManifestazione, CLng(Turno)
    End If
End Sub

' Le modifiche e la proiezione locale vengono confermate nella stessa transazione DAO.
Private Sub PTApplica(ByVal IdManifestazione As Long, ByVal Turno As Long, _
        Optional ByVal azione As String = "", Optional ByVal Id As Long = 0, _
        Optional ByVal IdGara As Long = 0, Optional ByVal posizione As Long = 1, _
        Optional ByVal Descrizione As String = "", Optional ByVal secondi As Long = 0, _
        Optional ByVal fineFissa As Variant)
    Dim db As Object, dati As Object, ws As Object, rs As Object
    Dim filtro As String, aperta As Boolean, errore As Long, dettaglio As String

    On Error GoTo Fallita
    Set db = CurrentDb
    Set ws = Application.DBEngine.Workspaces(0)
    Set dati = PTBackend(db, ws)
    filtro = PTFiltro(IdManifestazione, Turno)
    If azione = "pausa" Then PTCreaArchivioPause dati

    ws.BeginTrans
    aperta = True
    Select Case azione
        Case "intervallo"
            db.Execute "UPDATE [GareLocalità] SET intervalloGara=" & secondi & _
                " WHERE [IdGaraLocalità]=" & IdGara & " AND [IdLocalità]=" & _
                IdManifestazione & " AND Turno=" & Turno, FailOnError
            If db.RecordsAffected <> 1 Then Err.Raise vbObjectError + 611, , "Gara non disponibile."
        Case "pausa"
            If DCount("*", "GareLocalità", "[IdGaraLocalità]=" & IdGara & _
                    " AND [IdLocalità]=" & IdManifestazione & " AND Turno=" & Turno) <> 1 Then
                Err.Raise vbObjectError + 611, , "Selezionare una gara del turno."
            End If
            Set rs = dati.OpenRecordset("SELECT * FROM PTPause WHERE " & filtro & _
                " AND IdPausa=" & Id, DynasetDAO)
            If Id = 0 Then
                rs.AddNew
                rs!IdManifestazione = IdManifestazione
                rs!Turno = Turno
            Else
                If rs.EOF Then Err.Raise vbObjectError + 612, , "Pausa non più disponibile."
                rs.Edit
            End If
            rs!IdGara = IdGara
            rs!PosizioneGara = posizione
            rs!Descrizione = Descrizione
            rs!DurataSec = secondi
            rs!fineFissa = fineFissa
            rs.Update
            rs.Close
            Set rs = Nothing
        Case "elimina"
            If Not PTPausePresenti(dati) Then Err.Raise vbObjectError + 612, , "Pausa non più disponibile."
            dati.Execute "DELETE FROM PTPause WHERE " & filtro & " AND IdPausa=" & Id, FailOnError
            If dati.RecordsAffected <> 1 Then Err.Raise vbObjectError + 612, , "Pausa non più disponibile."
    End Select
    PTCalcolaTurno db, dati, IdManifestazione, Turno
    If azione = "pausa" Then
        Set rs = db.OpenRecordset("SELECT PosizioneGara FROM PTPosizioni WHERE " & filtro & _
            " AND IdGara=" & IdGara & " AND PosizioneGara=" & posizione, SnapshotDAO)
        If rs.EOF Then
            Err.Raise vbObjectError + 613, , "La serie di riferimento non è più disponibile. Ricalcolare il turno."
        End If
        rs.Close
        Set rs = Nothing
    End If
    ws.CommitTrans
    aperta = False
    If Not dati Is db Then dati.Close
    Exit Sub

Fallita:
    errore = Err.Number
    dettaglio = Err.Description
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close
    If aperta Then ws.Rollback
    If Not dati Is Nothing Then
        If Not dati Is db Then dati.Close
    End If
    On Error GoTo 0
    Err.Raise errore, "Previsione tempi", dettaglio
End Sub

Private Sub PTCalcolaTurno(ByVal db As Object, ByVal dati As Object, _
        ByVal IdManifestazione As Long, ByVal Turno As Long)
    Dim fonte As Object, orari As Object, seq As Object, posizioni As Object, pause As Object
    Dim riferimenti As Object, conteggi As Object, gruppi As Object, descrizioni As Object
    Dim elenco As Collection
    Dim filtro As String, crono As Long, IdGara As Long, indiceGara As Long, Ordine As Long
    Dim secSerie As Long, maxNuoto As Long, maxIntervallo As Long, Metri As Long
    Dim secRiga As Long, durata As Variant, orario As Variant, Fine As Variant, giorno As Variant
    Dim voce As String, nota As String, chiave As String, datiPausa As Variant
    Dim errore As Long, dettaglio As String

    On Error GoTo Fallita
    filtro = PTFiltro(IdManifestazione, Turno)
    Set riferimenti = CreateObject("Scripting.Dictionary")
    Set conteggi = CreateObject("Scripting.Dictionary")
    Set gruppi = CreateObject("Scripting.Dictionary")
    Set descrizioni = PTDescrizioniGare(db, IdManifestazione, Turno)
    Set orari = db.OpenRecordset("SELECT DataI, InizioGare FROM [LocalitàTurni] WHERE " & _
        "[IdLocalità]=" & IdManifestazione & " AND Turno=" & Turno, SnapshotDAO)
    orario = Null
    giorno = Null
    If Not orari.EOF Then
        giorno = orari!DataI
        If Not IsNull(orari!InizioGare) Then
            orario = orari!InizioGare
            If Not IsNull(giorno) Then orario = CDate(DateValue(giorno) + TimeValue(orario))
        End If
    End If
    orari.Close
    Set orari = Nothing

    Set fonte = db.OpenRecordset("SELECT S.SerieCrono, S.IdGara, S.GaraNum, S.CodGara, " & _
        "S.NuotoSec, S.TempoCentesimi, D.Metri, D.Descrizione, S.IntervalloSec " & _
        "FROM qryPTFonteSerie AS S LEFT JOIN Distanze AS D ON S.CodGara=D.IdGara " & _
        "WHERE S.IdManifestazione=" & IdManifestazione & " AND S.Turno=" & Turno & _
        " ORDER BY S.SerieCrono, S.GaraNum, S.IdGara", SnapshotDAO)

    db.Execute "DELETE FROM PTSequenza WHERE " & filtro, FailOnError
    db.Execute "DELETE FROM PTPosizioni WHERE " & filtro, FailOnError
    Set seq = db.OpenRecordset(TabSequenza, DynasetDAO)
    Set posizioni = db.OpenRecordset(TabPosizioni, DynasetDAO)

    ' Prima scansione: indice delle partenze distinte di ogni gara.
    Do Until fonte.EOF
        IdGara = fonte!IdGara
        crono = fonte!SerieCrono
        chiave = IdGara & ":" & crono
        If Not riferimenti.Exists(chiave) Then
            riferimenti.Add chiave, True
            indiceGara = 1
            If conteggi.Exists(IdGara) Then indiceGara = CLng(conteggi(IdGara)) + 1
            conteggi(IdGara) = indiceGara
            riferimenti.Add "G" & IdGara & ":" & indiceGara, crono
            posizioni.AddNew
            posizioni!IdManifestazione = IdManifestazione
            posizioni!Turno = Turno
            posizioni!IdGara = IdGara
            posizioni!PosizioneGara = indiceGara
            posizioni!SerieCrono = crono
            posizioni.Update
        End If
        fonte.MoveNext
    Loop

    If PTPausePresenti(dati) Then
        Set pause = dati.OpenRecordset("SELECT * FROM PTPause WHERE " & filtro & " ORDER BY IdPausa", SnapshotDAO)
        Do Until pause.EOF
            chiave = "G" & pause!IdGara & ":" & pause!PosizioneGara
            crono = 0
            If riferimenti.Exists(chiave) Then crono = CLng(riferimenti(chiave))
            If Not gruppi.Exists(crono) Then
                Set elenco = New Collection
                gruppi.Add crono, elenco
            End If
            Set elenco = gruppi(crono)
            elenco.Add Array(pause!idPausa.Value, pause!Descrizione.Value, pause!DurataSec.Value, pause!fineFissa.Value)
            pause.MoveNext
        Loop
        pause.Close
        Set pause = Nothing
    End If

    ' Seconda scansione: ogni cronologico costituisce una sola partenza fisica.
    If conteggi.Count > 0 Then fonte.MoveFirst
    Do Until fonte.EOF
        crono = fonte!SerieCrono
        secSerie = 0
        maxNuoto = 0
        maxIntervallo = 0
        Metri = 0
        voce = vbNullString
        Set conteggi = CreateObject("Scripting.Dictionary")
        Do Until fonte.EOF
            If fonte!SerieCrono <> crono Then Exit Do
            IdGara = fonte!IdGara
            If Not conteggi.Exists(IdGara) Then
                conteggi.Add IdGara, True
                If Len(voce) > 0 Then voce = voce & " | "
                If descrizioni.Exists(IdGara) Then
                    voce = voce & descrizioni(IdGara)
                Else
                    voce = voce & Nz(fonte!GaraNum, "?") & " - " & Nz(fonte!Descrizione, fonte!CodGara)
                End If
            End If
            If Metri = 0 Then Metri = Nz(fonte!Metri, 0)
            secRiga = fonte!NuotoSec + fonte!IntervalloSec
            If secRiga > secSerie Then secSerie = secRiga
            If fonte!TempoCentesimi > maxNuoto Then maxNuoto = fonte!TempoCentesimi
            If fonte!IntervalloSec > maxIntervallo Then maxIntervallo = fonte!IntervalloSec
            fonte.MoveNext
        Loop

        If gruppi.Exists(crono) Then
            Set elenco = gruppi(crono)
            For Each datiPausa In elenco
                nota = vbNullString
                Fine = PTFinePausa(orario, datiPausa(2), datiPausa(3), giorno, nota)
                durata = datiPausa(2)
                If Not IsNull(orario) And Not IsNull(Fine) Then durata = DateDiff("s", orario, Fine)
                PTAggiungiRiga seq, IdManifestazione, Turno, Ordine, crono, datiPausa(0), _
                    "Pausa", CStr(datiPausa(1)), orario, Fine, durata, nota
                orario = Fine
            Next datiPausa
        End If

        nota = vbNullString
        durata = secSerie
        If maxNuoto = 0 Then
            durata = PTStimaSenzaTempo(Metri)
            If IsNull(durata) Then
                nota = "Stima per distanza assente"
            Else
                durata = durata + maxIntervallo
            End If
        End If
        Fine = Null
        If Not IsNull(orario) And Not IsNull(durata) Then Fine = DateAdd("s", durata, orario)
        If IsNull(orario) And Len(nota) = 0 Then nota = "Orario di partenza non disponibile"
        PTAggiungiRiga seq, IdManifestazione, Turno, Ordine, crono, 0, "Serie", voce, orario, Fine, durata, nota
        orario = Fine
    Loop
    If gruppi.Exists(0&) Then
        Set elenco = gruppi(0&)
        For Each datiPausa In elenco
            PTAggiungiRiga seq, IdManifestazione, Turno, Ordine, 0, datiPausa(0), "Pausa", _
                CStr(datiPausa(1)), Null, Null, datiPausa(2), "Da riposizionare"
        Next datiPausa
    End If

    fonte.Close
    seq.Close
    posizioni.Close
    Exit Sub

Fallita:
    errore = Err.Number
    dettaglio = Err.Description
    On Error Resume Next
    If Not fonte Is Nothing Then fonte.Close
    If Not orari Is Nothing Then orari.Close
    If Not seq Is Nothing Then seq.Close
    If Not posizioni Is Nothing Then posizioni.Close
    If Not pause Is Nothing Then pause.Close
    On Error GoTo 0
    Err.Raise errore, "PTCalcolaTurno", dettaglio
End Sub

Private Function PTStimaSenzaTempo(ByVal Metri As Long) As Variant
    Select Case Metri
        Case 25, 50: PTStimaSenzaTempo = 60
        Case 100: PTStimaSenzaTempo = 120
        Case 200: PTStimaSenzaTempo = 180
        Case 400: PTStimaSenzaTempo = 360
        Case 800: PTStimaSenzaTempo = 600
        Case 1500: PTStimaSenzaTempo = 1200
        Case Else: PTStimaSenzaTempo = Null
    End Select
End Function

Private Function PTFinePausa(ByVal inizio As Variant, ByVal secondi As Long, _
        ByVal fineFissa As Variant, ByVal giorno As Variant, ByRef nota As String) As Variant
    Dim Fine As Date
    PTFinePausa = Null
    If IsNull(inizio) Then
        nota = "Inizio pausa non disponibile"
        Exit Function
    End If
    If IsNull(fineFissa) Then
        PTFinePausa = DateAdd("s", secondi, inizio)
        Exit Function
    End If
    Fine = CDate(fineFissa)
    If CDbl(Fine) < 1 Then
        If IsNull(giorno) Then
            Fine = DateValue(inizio) + TimeValue(Fine)
        Else
            Fine = DateValue(giorno) + TimeValue(Fine)
        End If
    ElseIf CDbl(inizio) < 1 And IsNull(giorno) Then
        nota = "Data del turno assente: usata la durata"
        PTFinePausa = DateAdd("s", secondi, inizio)
        Exit Function
    End If
    If DateDiff("s", inizio, Fine) < 0 Then
        nota = "Fine fissa già superata: usata la durata"
        PTFinePausa = DateAdd("s", secondi, inizio)
    Else
        nota = "Fine pausa fissata"
        PTFinePausa = Fine
    End If
End Function

Private Sub PTAggiungiRiga(ByVal rs As Object, ByVal IdManifestazione As Long, _
        ByVal Turno As Long, ByRef Ordine As Long, ByVal crono As Long, ByVal idPausa As Long, _
        ByVal Tipo As String, ByVal voce As String, ByVal inizio As Variant, ByVal Fine As Variant, _
        ByVal durata As Variant, ByVal nota As String)
    Ordine = Ordine + 1
    rs.AddNew
    rs!IdManifestazione = IdManifestazione
    rs!Turno = Turno
    rs!Ordine = Ordine
    If crono > 0 Then rs!SerieCrono = crono
    If idPausa > 0 Then rs!idPausa = idPausa
    rs!Tipo = Tipo
    rs!voce = Left$(voce, 255)
    rs!InizioPrevisto = inizio
    rs!FinePrevista = Fine
    rs!DurataSec = durata
    If Len(nota) > 0 Then rs!nota = nota
    rs.Update
End Sub

Public Function ApriPrevisioneTempi() As Boolean
    Dim IdManifestazione As Long, frm As Object
    On Error GoTo Fallita
    If Not CurrentProject.AllForms("LocalitàDati").IsLoaded Then
        MsgBox "Selezionare una manifestazione prima di aprire la previsione.", vbInformation
        Exit Function
    End If
    IdManifestazione = Nz(Forms("LocalitàDati").Controls("IdLocalità").Value, 0)
    If IdManifestazione <= 0 Then
        MsgBox "Selezionare una manifestazione prima di aprire la previsione.", vbInformation
        Exit Function
    End If

    DoCmd.OpenForm NomeMaschera
    Set frm = Forms(NomeMaschera)
    frm!txtManifestazione = IdManifestazione
    frm!cboTurno.RowSource = "SELECT DISTINCT Turno FROM [LocalitàTurni] WHERE [IdLocalità]=" & _
        IdManifestazione & " AND Turno Is Not Null ORDER BY Turno"
    frm!cboTurno.Requery
    frm!cboTurno = Null
    If frm!cboTurno.ListCount > 0 Then frm!cboTurno = frm!cboTurno.ItemData(0)
    PTAggiornaMaschera frm, True
    ApriPrevisioneTempi = True
    Exit Function
Fallita:
    RegistraEvento "modPrevisioneTempi.ApriPrevisioneTempi", "Errore " & Err.Number & ": " & Err.Description   ' rev. 18/12/2026
    MsgBox Err.Description, vbExclamation, "Previsione tempi"
End Function

Public Function PTComando(ByVal comando As String) As Boolean
    Dim frm As Object, IdManifestazione As Long, Turno As Long
    Dim IdGara As Long, posizione As Long, secondi As Long, Id As Long
    Dim Descrizione As String, fineFissa As Variant

    On Error GoTo Fallita
    Set frm = Forms(NomeMaschera)
    If comando = "aggiorna" Then
        PTAggiornaMaschera frm, True
        PTComando = True
        Exit Function
    End If
    If IsNull(frm!cboTurno.Value) Then Exit Function
    IdManifestazione = CLng(frm!txtManifestazione.Value)
    Turno = CLng(frm!cboTurno.Value)
    IdGara = PTIdentificativo(frm!cboGara.Value)
    Id = PTIdentificativo(frm!txtIdPausa.Value)

    Select Case comando
        Case "gara"
            PTMostraIntervallo frm
        Case "selezione"
            PTSelezionaRiga frm, IdManifestazione, Turno
        Case "nuova"
            PTSvuotaPausa frm
        Case "intervallo"
            If IdGara <= 0 Then Err.Raise vbObjectError + 620, , "Selezionare la gara."
            secondi = PTIntero(Nz(frm!txtIntervallo, 0), 0, 32767, "Intervallo in secondi")
            PTApplica IdManifestazione, Turno, "intervallo", 0, IdGara, 1, "", secondi
            PTAggiornaMaschera frm, False
        Case "pausa"
            If IdGara <= 0 Then Err.Raise vbObjectError + 620, , "Selezionare la gara."
            posizione = PTIntero(frm!txtPosizione.Value, 1, 32767, "Numero della partenza")
            If DCount("*", TabPosizioni, PTFiltro(IdManifestazione, Turno) & _
                    " AND IdGara=" & IdGara & " AND PosizioneGara=" & posizione) = 0 Then
                Err.Raise vbObjectError + 621, , "La partenza indicata non è presente nella gara selezionata."
            End If
            Descrizione = Trim$(Nz(frm!txtDescrizione, ""))
            If Len(Descrizione) = 0 Or Len(Descrizione) > 120 Then
                Err.Raise vbObjectError + 622, , "Inserire una descrizione da 1 a 120 caratteri."
            End If
            secondi = PTIntero(frm!txtDurata.Value, 1, 1440, "Durata stimata in minuti") * 60
            fineFissa = Null
            If Len(Trim$(Nz(frm!txtFineFissa, ""))) > 0 Then
                If InStr(1, frm!txtFineFissa.Value, ":") = 0 Or Not IsDate(frm!txtFineFissa.Value) Then
                    Err.Raise vbObjectError + 623, , "Indicare un orario valido, per esempio 10:45."
                End If
                fineFissa = CDate(frm!txtFineFissa)
            End If
            PTApplica IdManifestazione, Turno, "pausa", Id, IdGara, posizione, Descrizione, secondi, fineFissa
            PTAggiornaMaschera frm, False
        Case "elimina"
            If Id <= 0 Then Err.Raise vbObjectError + 624, , "Selezionare la riga della pausa da eliminare."
            If MsgBox("Eliminare la pausa selezionata?", vbQuestion + vbYesNo + vbDefaultButton2) = vbYes Then
                PTApplica IdManifestazione, Turno, "elimina", Id
                PTAggiornaMaschera frm, False
            End If
    End Select
    PTComando = True
    Exit Function
Fallita:
    MsgBox Err.Number & " - " & Err.Description, vbExclamation, "Previsione tempi"
End Function

Public Function PTIntervalloIndividuali() As Boolean
    Dim frm As Object, db As Object, ws As Object, dati As Object, rs As Object
    Dim IdManifestazione As Long, secondi As Long, numeroGare As Long
    Dim risposta As String, origine As String, criteri As String, valore As String
    Dim manifestazione As String, fase As String, transazione As Boolean
    Dim numeroErrore As Long, dettaglio As String

    On Error GoTo Fallita
    fase = "selezione della manifestazione"
    Set frm = Forms(NomeMaschera)
    IdManifestazione = PTIdentificativo(frm!txtManifestazione.Value)
    If IdManifestazione <= 0 Then
        MsgBox "Aprire Previsione tempi per la manifestazione interessata.", vbInformation, "Previsione tempi"
        Exit Function
    End If
    manifestazione = Nz(DLookup("[Descrizione]", "[Località]", "[IdLocalità]=" & IdManifestazione), "")
    If Len(manifestazione) = 0 Then manifestazione = "Manifestazione " & IdManifestazione

    fase = "lettura del nuovo intervallo"
    risposta = Trim$(InputBox("Manifestazione: " & manifestazione & vbCrLf & _
        "Inserire l'intervallo in secondi per tutte le gare individuali." & vbCrLf & _
        "Con 0 si usa l'intervallo generale.", "Intervallo gare individuali"))
    If Len(risposta) = 0 Then Exit Function
    secondi = PTIntero(risposta, 0, 32767, "Intervallo in secondi")

    fase = "conteggio delle gare da aggiornare"
    Set db = CurrentDb
    origine = "[GareLocalità] AS G INNER JOIN [Distanze] AS D ON G.[IdGara]=D.[IdGara]"
    criteri = " WHERE G.[IdLocalità]=" & IdManifestazione & " AND D.[Staffetta]=False" & _
        " AND (G.[intervalloGara] Is Null OR G.[intervalloGara]<>" & secondi & ")"
    Set rs = db.OpenRecordset("SELECT Count(*) AS DaAggiornare FROM " & origine & criteri, SnapshotDAO)
    numeroGare = CLng(rs.Fields("DaAggiornare").Value)
    rs.Close
    Set rs = Nothing
    If numeroGare = 0 Then
        MsgBox "Non ci sono gare individuali da aggiornare.", vbInformation, "Previsione tempi"
        Exit Function
    End If

    valore = secondi & " secondi"
    If secondi = 0 Then valore = "intervallo generale della manifestazione"
    If MsgBox(manifestazione & vbCrLf & "Gare individuali da aggiornare: " & numeroGare & _
            " (tutti i turni)" & vbCrLf & "Valore: " & valore & vbCrLf & _
            "Gli intervalli personalizzati diversi da questo valore verranno sostituiti." & vbCrLf & _
            "Applicare la modifica?", vbQuestion + vbYesNo + vbDefaultButton2, _
            "Intervallo gare individuali") <> vbYes Then Exit Function

    fase = "salvataggio degli intervalli"
    Set ws = Application.DBEngine.Workspaces(0)
    Set dati = PTBackend(db, ws)
    ws.BeginTrans
    transazione = True
    db.Execute "UPDATE " & origine & " SET G.[intervalloGara]=" & secondi & criteri, FailOnError
    If db.RecordsAffected <> numeroGare Then
        Err.Raise vbObjectError + 626, , "Il numero di gare da aggiornare è cambiato. Riprova."
    End If

    fase = "ricalcolo dei turni"
    Set rs = db.OpenRecordset("SELECT DISTINCT [Turno] FROM [LocalitàTurni] WHERE " & _
        "[IdLocalità]=" & IdManifestazione & " AND [Turno] Is Not Null ORDER BY [Turno]", SnapshotDAO)
    Do Until rs.EOF
        PTCalcolaTurno db, dati, IdManifestazione, CLng(rs.Fields("Turno").Value)
        rs.MoveNext
    Loop
    rs.Close
    Set rs = Nothing
    ws.CommitTrans
    transazione = False
    If Not dati Is db Then dati.Close
    Set dati = Nothing

    fase = "aggiornamento della maschera dopo il salvataggio"
    PTAggiornaMaschera frm, False
    MsgBox "Gare individuali aggiornate: " & numeroGare & ".", vbInformation, "Previsione tempi"
    PTIntervalloIndividuali = True
    Exit Function

Fallita:
    numeroErrore = Err.Number
    dettaglio = Err.Description
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close
    If transazione Then ws.Rollback
    If Not dati Is Nothing Then
        If Not dati Is db Then dati.Close
    End If
    On Error GoTo 0
    MsgBox numeroErrore & " - " & fase & ": " & dettaglio, vbExclamation, "Previsione tempi"
End Function

Private Function PTIdentificativo(ByVal valore As Variant) As Long
    If IsNumeric(valore) Then PTIdentificativo = CLng(valore)
End Function

Private Function PTIntero(ByVal valore As Variant, ByVal minimo As Long, _
        ByVal massimo As Long, ByVal nomeCampo As String) As Long
    Dim Numero As Double
    If IsNumeric(valore) Then
        Numero = CDbl(valore)
        If Numero >= minimo And Numero <= massimo And Numero = Fix(Numero) Then
            PTIntero = CLng(Numero)
            Exit Function
        End If
    End If
    Err.Raise vbObjectError + 625, , nomeCampo & ": inserire un intero tra " & minimo & " e " & massimo & "."
End Function

Private Sub PTAggiornaMaschera(ByVal frm As Object, ByVal ricalcola As Boolean)
    Dim IdManifestazione As Long, Turno As Long, IdGara As Long, filtro As String
    Dim db As Object, rs As Object
    Dim numeroSerie As Long, avvisi As Long, inizio As Variant, Fine As Variant, inizioTurno As Variant

    IdGara = PTIdentificativo(frm!cboGara.Value)
    frm!lstSequenza.RowSource = vbNullString
    frm!lstSequenza.ControlTipText = vbNullString
    frm!cboGara.RowSource = vbNullString
    frm!lblRiepilogo.Caption = vbNullString
    frm!cboGara = Null
    PTMostraIntervallo frm
    PTSvuotaPausa frm
    If IsNull(frm!cboTurno) Then
        frm!lblRiepilogo.Caption = "Nessun turno definito."
        Exit Sub
    End If

    IdManifestazione = frm!txtManifestazione
    Turno = frm!cboTurno
    filtro = PTFiltro(IdManifestazione, Turno)
    If ricalcola Then PTAggiornaPrevisione IdManifestazione, Turno

    frm!lstSequenza.RowSource = "SELECT Ordine, IdPausa, Tipo, SerieCrono, Voce, " & _
        "Format(InizioPrevisto,'hh:nn:ss') AS [Inizio], Format(FinePrevista,'hh:nn:ss') AS [Fine], " & _
        "DurataSec AS [Secondi], Nota FROM PTSequenza WHERE " & filtro & " ORDER BY Ordine"

    frm!cboGara.RowSource = "SELECT G.[IdGaraLocalità], " & PTVoceGaraSQL() & _
        " AS Gara, P.NumeroSerie, Format(P.InizioPrevisto,'hh:nn:ss') AS [Inizio] " & _
        "FROM (" & PTGareJoinSQL() & ") " & _
        "LEFT JOIN qryPTInizioGara AS P ON (G.[IdGaraLocalità]=P.IdGara) AND " & _
        "(G.[IdLocalità]=P.IdManifestazione) AND (G.Turno=P.Turno) " & _
        "WHERE G.[IdLocalità]=" & IdManifestazione & " AND G.Turno=" & Turno & _
        " ORDER BY G.GaraNum, G.[IdGaraLocalità]"
    frm!lstSequenza.Requery
    frm!cboGara.Requery
    If IdGara > 0 Then
        If DCount("*", "GareLocalità", "[IdGaraLocalità]=" & IdGara & _
                " AND [IdLocalità]=" & IdManifestazione & " AND Turno=" & Turno) > 0 Then
            frm!cboGara = IdGara
            PTMostraIntervallo frm
        End If
    End If

    Set db = CurrentDb
    Set rs = db.OpenRecordset("SELECT InizioPrevisto, FinePrevista FROM PTSequenza WHERE " & filtro & _
        " AND Tipo='Serie' ORDER BY Ordine", SnapshotDAO)
    If rs.EOF Then
        frm!lblRiepilogo.Caption = "Nessuna serie assegnata nel turno."
    Else
        inizio = rs!InizioPrevisto
        rs.MoveLast
        Fine = rs!FinePrevista
        numeroSerie = rs.RecordCount
        frm!lblRiepilogo.Caption = numeroSerie & " serie   |   Prima partenza " & PTOrarioBreve(inizio) & _
            "   |   Fine stimata " & PTOrarioBreve(Fine)
        inizioTurno = DLookup("InizioPrevisto", TabSequenza, filtro & " AND Ordine=1")
        If Not IsNull(inizioTurno) And Not IsNull(Fine) Then
            frm!lblRiepilogo.Caption = frm!lblRiepilogo.Caption & _
                "   |   Durata " & PTVisualizzaDurata(DateDiff("s", inizioTurno, Fine))
        End If
    End If
    rs.Close
    avvisi = DCount("*", TabSequenza, filtro & " AND Nota Is Not Null AND Nota<>'Fine pausa fissata'")
    If avvisi > 0 Then
        frm!lblRiepilogo.Caption = frm!lblRiepilogo.Caption & "   |   Avvisi " & avvisi
    End If
End Sub

Private Function PTOrarioBreve(ByVal valore As Variant) As String
    If IsNull(valore) Then
        PTOrarioBreve = "—"
    Else
        PTOrarioBreve = Format$(valore, "hh:nn:ss")
    End If
End Function

Private Function PTVisualizzaDurata(ByVal secondi As Long) As String
    PTVisualizzaDurata = Format$(secondi \ 3600, "00") & ":" & _
        Format$((secondi Mod 3600) \ 60, "00") & ":" & Format$(secondi Mod 60, "00")
End Function

Private Sub PTMostraIntervallo(ByVal frm As Object)
    Dim Gara As Access.ComboBox
    Dim IdGara As Long

    Set Gara = frm.Controls("cboGara")
    IdGara = PTIdentificativo(Gara.Value)
    frm!txtIntervallo.Value = Null
    frm!lblGara.Caption = vbNullString
    Gara.ControlTipText = vbNullString
    If IdGara <= 0 Then Exit Sub
    frm!txtIntervallo.Value = DLookup("intervalloGara", "GareLocalità", "[IdGaraLocalità]=" & IdGara)
    Gara.ControlTipText = Left$(Nz(Gara.Column(1), ""), 255)
    frm!lblGara.Caption = Nz(Gara.Column(2), 0) & " partenze   |   Inizio " & _
        Nz(Gara.Column(3), "—")
End Sub

Private Sub PTSvuotaPausa(ByVal frm As Object)
    frm!txtIdPausa = Null
    frm!txtPosizione = 1
    frm!txtDescrizione = Null
    frm!txtDurata = Null
    frm!txtFineFissa = Null
    frm!lblPausa.Caption = "Nuova pausa"
End Sub

Private Sub PTSelezionaRiga(ByVal frm As Object, ByVal IdManifestazione As Long, ByVal Turno As Long)
    Dim elenco As Access.ListBox
    Dim ws As Object, db As Object, dati As Object, rs As Object
    Dim Ordine As Long, Id As Long, crono As Long, IdGara As Long, filtro As String
    Dim fase As String, Numero As Long, dettaglio As String

    On Error GoTo Fallita
    fase = "lettura della riga selezionata"
    Set elenco = frm.Controls("lstSequenza")
    Ordine = PTIdentificativo(elenco.Value)
    If Ordine <= 0 Then Exit Sub
    filtro = PTFiltro(IdManifestazione, Turno)
    Set db = CurrentDb
    Set rs = db.OpenRecordset("SELECT Tipo, SerieCrono, IdPausa, Voce FROM PTSequenza WHERE " & _
        filtro & " AND Ordine=" & Ordine, SnapshotDAO)
    If rs.EOF Then GoTo Uscita
    elenco.ControlTipText = Nz(rs.Fields("Voce").Value, "")

    If rs.Fields("Tipo").Value = "Serie" Then
        fase = "lettura delle gare della serie selezionata"
        crono = PTIdentificativo(rs.Fields("SerieCrono").Value)
        rs.Close
        Set rs = Nothing
        If crono <= 0 Then Exit Sub
        IdGara = PTIdentificativo(frm!cboGara.Value)
        Set rs = db.OpenRecordset("SELECT [IdGara], [PosizioneGara] FROM [PTPosizioni] WHERE " & _
            filtro & " AND [SerieCrono]=" & crono & " ORDER BY [IdGara]", SnapshotDAO)
        PTSvuotaPausa frm
        If Not rs.EOF Then
            If IdGara > 0 Then
                rs.FindFirst "[IdGara]=" & IdGara
                If rs.NoMatch Then rs.MoveFirst
            End If
            fase = "compilazione della gara e del numero di partenza"
            frm!cboGara.Value = CLng(rs.Fields("IdGara").Value)
            frm!txtPosizione.Value = CLng(rs.Fields("PosizioneGara").Value)
            fase = "lettura dell'intervallo della gara"
            PTMostraIntervallo frm
        End If
        GoTo Uscita
    End If

    fase = "lettura della pausa"
    Id = PTIdentificativo(rs.Fields("IdPausa").Value)
    rs.Close
    Set rs = Nothing
    If Id <= 0 Then Exit Sub
    PTSvuotaPausa frm
    Set ws = Application.DBEngine.Workspaces(0)
    Set dati = PTBackend(db, ws)
    Set rs = dati.OpenRecordset("SELECT * FROM PTPause WHERE " & filtro & " AND IdPausa=" & Id, SnapshotDAO)
    If Not rs.EOF Then
        frm!txtIdPausa.Value = Id
        IdGara = CLng(rs.Fields("IdGara").Value)
        frm!cboGara.Value = Null
        If DCount("*", "GareLocalità", "[IdGaraLocalità]=" & IdGara & _
                " AND [IdLocalità]=" & IdManifestazione & " AND Turno=" & Turno) > 0 Then
            frm!cboGara.Value = IdGara
        End If
        PTMostraIntervallo frm
        frm!txtPosizione.Value = CLng(rs.Fields("PosizioneGara").Value)
        frm!txtDescrizione.Value = rs.Fields("Descrizione").Value
        frm!txtDurata.Value = rs.Fields("DurataSec").Value / 60
        If Not IsNull(rs.Fields("FineFissa").Value) Then
            If CDbl(rs.Fields("FineFissa").Value) < 1 Then
                frm!txtFineFissa.Value = Format$(rs.Fields("FineFissa").Value, "hh:nn:ss")
            Else
                frm!txtFineFissa.Value = Format$(rs.Fields("FineFissa").Value, "dd/mm/yyyy hh:nn:ss")
            End If
        End If
        frm!lblPausa.Caption = "Modifica pausa selezionata"
    End If

Uscita:
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close
    If Not dati Is Nothing Then
        If Not dati Is db Then dati.Close
    End If
    On Error GoTo 0
    If Numero <> 0 Then Err.Raise Numero, "PTSelezionaRiga", fase & ": " & dettaglio
    Exit Sub

Fallita:
    Numero = Err.Number
    dettaglio = Err.Description
    Resume Uscita
End Sub

Public Function PTChiudi() As Boolean
    DoCmd.Close acForm, NomeMaschera, acSaveNo
    PTChiudi = True
End Function

Public Function PTPrimaDiStampareSerie() As Boolean
    Dim IdManifestazione As Long
    On Error GoTo Fallita
    IdManifestazione = PTIdentificativo(Forms("ImpostaLocalitàMeeting").Controls("CercaLocalità").Value)
    If IdManifestazione <= 0 Then
        Err.Raise vbObjectError + 633, , "Selezionare la manifestazione da stampare."
    End If
    PTAggiornaPrevisione IdManifestazione
    PTPrimaDiStampareSerie = True
    Exit Function
Fallita:
    RegistraEvento "modPrevisioneTempi.PTPrimaDiStampareSerie", "Errore " & Err.Number & ": " & Err.Description   ' rev. 18/12/2026
    MsgBox Err.Description, vbExclamation, "Orari previsti della stampa"
    DoCmd.CancelEvent
End Function
