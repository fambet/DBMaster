Attribute VB_Name = "modEsportaPrevisioneTempi"
Option Compare Database
Option Explicit

#If VBA7 Then
Private Declare PtrSafe Function ApriConWindows Lib "shell32.dll" Alias "ShellExecuteW" ( _
    ByVal finestra As LongPtr, ByVal azione As LongPtr, ByVal file As LongPtr, _
    ByVal argomenti As LongPtr, ByVal cartella As LongPtr, ByVal mostra As Long) As LongPtr
#Else
Private Declare Function ApriConWindows Lib "shell32.dll" Alias "ShellExecuteW" ( _
    ByVal finestra As Long, ByVal azione As Long, ByVal file As Long, _
    ByVal argomenti As Long, ByVal cartella As Long, ByVal mostra As Long) As Long
#End If

Private Const SnapshotDAO As Long = 4
Private Const UltimaRigaModello As Long = 50
Private Const xlFoglioSingolo As Long = -4167
Private Const xlPDF As Long = 0
Private Const xlCartellaXlsx As Long = 51
Private Const xlCalcoloAutomatico As Long = -4105
Private Const xlA4 As Long = 9
Private Const xlVerticale As Long = 1
Private Const MostraFinestraNormale As Long = 1

Public Function EsportaPrevisioneTempi(ByVal cartella As String, _
        ByVal IdManifestazione As Long, ByVal localita As String) As Boolean
    Dim fs As Object, excel As Object, libro As Object, foglio As Object
    Dim db As Object, turni As Object, serie As Object, gare As Object, turniElaborati As Object
    Dim modello As String, destinazione As String, temporaneo As String, backup As String, appoggio As String
    Dim fase As String, Turno As Long, mancanti As Long, Numero As Long
    Dim formato As VbMsgBoxResult, timing As Boolean, pubblicato As Boolean, dettaglio As String, esito As String
    Dim suffisso As String, estensione As String, prossimoFoglio As Long
    Dim nomeBase As String, copia As Long
    Dim inizioTurno As Variant, giorno As Variant, AperturaVasca As Variant
    Dim primaRiga As Long, ultimaRiga As Long

    On Error GoTo Fallita
    fase = "Verifica della manifestazione e del modello"
    If IdManifestazione <= 0 Then Err.Raise vbObjectError + 670, , "Selezionare la manifestazione."
    Set fs = CreateObject("Scripting.FileSystemObject")
    Set db = CurrentDb
    Set turni = db.OpenRecordset("SELECT [Turno], [DataI], [InizioGare], [AperturaVasca] FROM [LocalitàTurni] WHERE " & _
        "[IdLocalità]=" & IdManifestazione & " AND [Turno] Is Not Null ORDER BY [Turno]", SnapshotDAO)
    If turni.EOF Then Err.Raise vbObjectError + 672, , "La manifestazione non ha turni da esportare."

    fase = "Individuazione dei turni con serie elaborate"
    Set turniElaborati = CreateObject("Scripting.Dictionary")
    Set serie = db.OpenRecordset("SELECT DISTINCT [Turno] FROM [qryPTFonteSerie] WHERE " & _
        "[IdManifestazione]=" & IdManifestazione & " AND [Turno] Is Not Null", SnapshotDAO)
    Do Until serie.EOF
        turniElaborati.Add CLng(serie.Fields("Turno").Value), True
        serie.MoveNext
    Loop
    serie.Close
    Set serie = Nothing
    timing = (turniElaborati.Count > 0)
    If timing Then
        formato = MsgBox("Scegliere il formato del timing previsto." & vbCrLf & vbCrLf & _
            "Sì - Stampa PDF" & vbCrLf & _
            "No - Excel modificabile, con ricalcolo degli orari" & vbCrLf & _
            "Annulla - Esci dall'esportazione", _
            vbQuestion Or vbYesNoCancel, "Previsione tempi gara")
        If formato = vbCancel Then GoTo Uscita
    End If

    fase = "Preparazione del file"
    appoggio = fs.BuildPath(cartella, "AppoggioFile")
    If Not fs.FolderExists(appoggio) Then fs.CreateFolder appoggio
    If timing Then
        suffisso = "_TimingGara"
        If formato = vbYes Then
            estensione = ".pdf"
        Else
            estensione = ".xlsx"
        End If
    Else
        suffisso = "_TempiGara"
        estensione = ".xls"
        modello = fs.BuildPath(fs.BuildPath(cartella, "modelli"), "TempiGara.xls")
        If Not fs.FileExists(modello) Then Err.Raise vbObjectError + 671, , "Modello assente: " & modello
    End If
    nomeBase = NomePrevisioneFile(localita, IdManifestazione) & suffisso
    destinazione = fs.BuildPath(appoggio, nomeBase & estensione)
    If formato = vbNo Then
        copia = 1
        Do While fs.FileExists(destinazione)
            copia = copia + 1
            destinazione = fs.BuildPath(appoggio, nomeBase & "_" & copia & estensione)
        Loop
    End If
    temporaneo = fs.BuildPath(appoggio, fs.GetTempName & estensione)

    fase = "Avvio di Excel"
    Set excel = CreateObject("Excel.Application")
    excel.DisplayAlerts = False
    excel.AutomationSecurity = 3

    If timing Then
        Set libro = excel.Workbooks.Add(xlFoglioSingolo)
        If formato = vbNo Then
            libro.Date1904 = False
            excel.Calculation = xlCalcoloAutomatico
        Else
            Set foglio = libro.Worksheets(1)
            foglio.Name = "Timing"
            PreparaTimingPDF foglio, localita
            ultimaRiga = 2
        End If
        Do Until turni.EOF
            Turno = CLng(turni.Fields("Turno").Value)
            fase = "Timing del turno " & Turno
            If formato = vbYes Then
                primaRiga = ultimaRiga + 2
            Else
                primaRiga = 1
                If prossimoFoglio = 0 Then
                    Set foglio = libro.Worksheets(1)
                Else
                    Set foglio = libro.Worksheets.Add(, libro.Worksheets(libro.Worksheets.Count))
                End If
                prossimoFoglio = prossimoFoglio + 1
                foglio.Name = "T" & Turno
            End If
            inizioTurno = turni.Fields("InizioGare").Value
            giorno = turni.Fields("DataI").Value
            AperturaVasca = turni.Fields("AperturaVasca").Value
            If Not IsNull(inizioTurno) And Not IsNull(giorno) Then _
                inizioTurno = CDate(DateValue(giorno) + TimeValue(inizioTurno))
            If turniElaborati.Exists(Turno) Then
                PTAggiornaPrevisione IdManifestazione, Turno
                ScriviTimingTurno foglio, db, IdManifestazione, Turno, localita, giorno, inizioTurno, AperturaVasca, _
                    mancanti, (formato = vbNo), primaRiga, ultimaRiga
            ElseIf formato = vbYes Then
                ScriviTestataTurnoPDF foglio, primaRiga, Turno, giorno, AperturaVasca
                ultimaRiga = primaRiga + 1
                RigaEstesa foglio, ultimaRiga, "Turno da elaborare. Nessuna serie cronologica assegnata.", 15
            Else
                PreparaTiming foglio, Turno, localita, giorno, AperturaVasca
                RigaEstesa foglio, 4, "Turno da elaborare. Nessuna serie cronologica assegnata."
            End If
            If formato = vbNo Then Set foglio = Nothing
            turni.MoveNext
        Loop
        If formato = vbYes Then
            fase = "Salvataggio del timing PDF"
            ImpostaPaginaTiming foglio, ultimaRiga
            Set foglio = Nothing
            libro.ExportAsFixedFormat xlPDF, temporaneo, 0, True, False
        Else
            fase = "Salvataggio del timing Excel"
            libro.SaveAs temporaneo, xlCartellaXlsx
        End If
    Else
        fase = "Apertura della copia del modello Excel"
        fs.CopyFile modello, temporaneo, False
        Set libro = excel.Workbooks.Open(temporaneo, 0, False)
        If libro.ReadOnly Then Err.Raise vbObjectError + 673, , "La copia Excel risulta in sola lettura."
        For Each foglio In libro.Worksheets
            If foglio.Name Like "T#" Then foglio.Range("G2:G3").ClearContents
        Next foglio
        Set foglio = Nothing
        ' Copiare gli eventuali turni aggiuntivi prima di scrivere sul foglio T6.
        Do Until turni.EOF
            Set foglio = OttieniFoglioTurno(libro, "T" & CLng(turni.Fields("Turno").Value))
            Set foglio = Nothing
            turni.MoveNext
        Loop
        turni.MoveFirst
        Do Until turni.EOF
            Turno = CLng(turni.Fields("Turno").Value)
            fase = "Stima storica del turno " & Turno
            Set gare = DatiTurnoStimato(db, IdManifestazione, Turno)
            Set foglio = libro.Worksheets("T" & Turno)
            ScriviTurnoStimato foglio, gare
            Set foglio = Nothing
            gare.Close
            Set gare = Nothing
            turni.MoveNext
        Loop
        fase = "Salvataggio della stima Excel"
        libro.Save
    End If
    libro.Close False
    Set libro = Nothing
    excel.Quit
    Set excel = Nothing

    fase = "Pubblicazione del file"
    If formato <> vbNo And fs.FileExists(destinazione) Then
        backup = fs.BuildPath(appoggio, fs.GetTempName & estensione)
        Name destinazione As backup
    End If
    Name temporaneo As destinazione
    pubblicato = True
    EsportaPrevisioneTempi = True
    esito = "Previsione tempi esportata in:" & vbCrLf & destinazione
    If mancanti > 0 Then esito = esito & vbCrLf & vbCrLf & _
        "Gare senza orario di fine previsto nei turni elaborati: " & mancanti & "."
    GoTo Uscita

Fallita:
    Numero = Err.Number
    dettaglio = Err.Description
    esito = fase & vbCrLf & Numero & " - " & dettaglio

Uscita:
    On Error Resume Next
    Set foglio = Nothing
    If Not gare Is Nothing Then gare.Close
    If Not serie Is Nothing Then serie.Close
    If Not turni Is Nothing Then turni.Close
    If Not libro Is Nothing Then libro.Close False
    If Not excel Is Nothing Then excel.Quit
    If Len(backup) > 0 And Not fs Is Nothing Then
        If fs.FileExists(backup) Then
            If pubblicato Then
                fs.DeleteFile backup
            ElseIf Not fs.FileExists(destinazione) Then
                Err.Clear
                Name backup As destinazione
                If Err.Number <> 0 Then esito = esito & vbCrLf & "Copia precedente: " & backup
            Else
                esito = esito & vbCrLf & "Copia precedente: " & backup
            End If
        End If
    End If
    If Len(temporaneo) > 0 And Not fs Is Nothing Then
        If fs.FileExists(temporaneo) Then fs.DeleteFile temporaneo
    End If
    On Error GoTo 0

    If pubblicato Then
        MsgBox esito, vbInformation, "Previsione tempi gara"
        ApriFileEsportato destinazione
    ElseIf Len(esito) > 0 Then
        MsgBox esito, vbExclamation, "Previsione tempi gara"
    End If
End Function

Private Sub ApriFileEsportato(ByVal Percorso As String)
#If VBA7 Then
    Dim esito As LongPtr
#Else
    Dim esito As Long
#End If
    Dim explorer As String, argomenti As String

    ' Zero per l'azione lascia a Windows la scelta del comando predefinito del file.
    esito = ApriConWindows(0, 0, StrPtr(Percorso), 0, 0, MostraFinestraNormale)
    If esito > 32 Then Exit Sub

    MsgBox "File salvato. Windows non è riuscito ad aprirlo automaticamente (codice " & esito & ")." & _
        vbCrLf & vbCrLf & Percorso, vbInformation, "Previsione tempi gara"
    explorer = Environ$("WINDIR") & "\explorer.exe"
    argomenti = "/select,""" & Percorso & """"
    Call ApriConWindows(0, 0, StrPtr(explorer), StrPtr(argomenti), 0, MostraFinestraNormale)
End Sub

Private Function DatiTurnoStimato(ByVal db As Object, ByVal IdManifestazione As Long, _
        ByVal Turno As Long) As Object
    Dim qry As Object, par As Object
    Set qry = db.CreateQueryDef("", _
        "SELECT Q.N_G, Q.Gara, Q.Sesso, Q.TMedio, Q.Intervallo, Q.Batterie, Q.[Ora Inizio] " & _
        "FROM qryCalcoloTempiPerGara AS Q ORDER BY Q.N_G, Q.Gara, Q.Sesso;")
    For Each par In qry.Parameters
        Select Case LCase$(Replace(Replace(par.Name, "[", ""), "]", ""))
            Case "turnoimp"
                par.Value = Turno
            Case "forms!impostalocalitàmeeting!cercalocalità"
                par.Value = IdManifestazione
            Case Else
                Err.Raise vbObjectError + 674, , "Parametro inatteso nella stima storica: " & par.Name
        End Select
    Next par
    Set DatiTurnoStimato = qry.OpenRecordset(SnapshotDAO)
End Function

Private Function OttieniFoglioTurno(ByVal libro As Object, ByVal Nome As String) As Object
    Dim foglio As Object, riferimento As Object
    For Each foglio In libro.Worksheets
        If StrComp(foglio.Name, Nome, vbTextCompare) = 0 Then
            Set OttieniFoglioTurno = foglio
            Exit Function
        End If
    Next foglio
    Set riferimento = libro.Worksheets("T6")
    riferimento.Copy , libro.Worksheets(libro.Worksheets.Count)
    Set foglio = libro.Worksheets(libro.Worksheets.Count)
    foglio.Name = Nome
    Set OttieniFoglioTurno = foglio
End Function

Private Sub ScriviTurnoStimato(ByVal foglio As Object, ByVal righe As Object)
    Dim dati As Variant, celle() As Variant
    Dim i As Long, n As Long, col As Long, ultima As Long
    Dim tutteMiste As Boolean

    If righe.EOF Then Exit Sub
    dati = righe.GetRows()
    n = UBound(dati, 2) + 1
    ultima = n + 1
    If ultima > foglio.Rows.Count Then
        Err.Raise vbObjectError + 675, , "Troppe righe per il formato XLS: " & n
    End If
    If ultima > UltimaRigaModello Then foglio.Range("A" & UltimaRigaModello & ":J" & ultima).FillDown

    ReDim celle(1 To n, 1 To 7)
    tutteMiste = True
    For i = 0 To n - 1
        For col = 0 To 5
            celle(i + 1, col + 1) = Nz(dati(col, i), Empty)
        Next col
        If Not SessoMistoTiming(dati(2, i)) Then tutteMiste = False
        If Not IsNull(dati(6, i)) Then celle(i + 1, 7) = CDbl(TimeValue(dati(6, i)))
    Next i
    foglio.Range("A2:G" & ultima).Value2 = celle
    foglio.Columns("C").Hidden = tutteMiste
    foglio.Calculate
End Sub

Private Function NomePrevisioneFile(ByVal localita As String, ByVal IdManifestazione As Long) As String
    Dim carattere As Variant
    For Each carattere In Array(".", "'", " ", """")
        localita = Replace(localita, CStr(carattere), "")
    Next carattere
    For Each carattere In Array("/", "\", ":", "*", "?", "<", ">", "|")
        localita = Replace(localita, CStr(carattere), "-")
    Next carattere
    If Len(localita) = 0 Then localita = "Manifestazione" & IdManifestazione
    NomePrevisioneFile = UCase$(localita)
End Function

Private Sub ScriviTimingTurno(ByVal foglio As Object, ByVal db As Object, ByVal IdManifestazione As Long, _
        ByVal Turno As Long, ByVal localita As String, ByVal giorno As Variant, _
        ByVal inizioTurno As Variant, ByVal AperturaVasca As Variant, _
        ByRef mancanti As Long, ByVal modificabile As Boolean, ByVal primaRiga As Long, ByRef ultimaRiga As Long)
    Dim rs As Object, filtro As String, riga As Long, primaPausa As Long
    Dim fineTurno As Variant, inizioGara As Variant, fineGara As Variant, durata As String, stato As String
    Dim nSerie As Long, nGare As Long, nPause As Long, nDaRiposizionare As Long, mancantiTurno As Long
    Dim ultimaColonna As String, rigaPrimaFine As Long, rigaUltimoInizio As Long
    Dim ultimaFine As Variant, ultimoInizio As Variant
    Dim progressiviSerie As Object, ultimaSerieGara As Object, serieRaggiunte As Long
    Dim codiceCategoria As String, Categoria As String, categoriaDistintiva As Boolean
    Dim rigaIntestazione As Long, altezzaIntestazione As Double, altezzaRiga As Double
    Dim Sesso As Variant, tutteMiste As Boolean

    If modificabile Then
        PreparaTiming foglio, Turno, localita, giorno, AperturaVasca
        rigaIntestazione = 6
        altezzaIntestazione = 22
        altezzaRiga = 21
        ultimaColonna = "N"
    Else
        ScriviTestataTurnoPDF foglio, primaRiga, Turno, giorno, AperturaVasca
        rigaIntestazione = primaRiga + 3
        altezzaIntestazione = 17
        altezzaRiga = 14
        ultimaColonna = "G"
    End If
    filtro = "[IdManifestazione]=" & IdManifestazione & " AND [Turno]=" & Turno
    If modificabile Then Set progressiviSerie = CreateObject("Scripting.Dictionary")
    Set rs = db.OpenRecordset("SELECT [Tipo], [SerieCrono], [FinePrevista] FROM [PTSequenza] WHERE " & _
        filtro & " ORDER BY [Ordine]", SnapshotDAO)
    fineTurno = Null
    Do Until rs.EOF
        If rs.Fields("Tipo").Value = "Serie" Then
            nSerie = nSerie + 1
            If modificabile Then progressiviSerie.Add CLng(rs.Fields("SerieCrono").Value), nSerie
            fineTurno = rs.Fields("FinePrevista").Value
        ElseIf rs.Fields("Tipo").Value = "Pausa" Then
            If IsNull(rs.Fields("SerieCrono").Value) Then
                nDaRiposizionare = nDaRiposizionare + 1
            Else
                nPause = nPause + 1
            End If
        End If
        rs.MoveNext
    Loop
    rs.Close

    If modificabile Then Set ultimaSerieGara = UltimeSerieTiming(db, filtro)
    Set rs = db.OpenRecordset(SqlGareTiming(IdManifestazione, Turno), SnapshotDAO)
    ScriviRigaTiming foglio, rigaIntestazione, "N.", "Gara", "Sesso", "Categoria", "Serie", "Inizio prev.", "Fine prev."
    If modificabile Then PreparaOrariExcel foglio, inizioTurno
    StileIntestazione foglio, rigaIntestazione, ultimaColonna, altezzaIntestazione
    riga = rigaIntestazione + 1
    tutteMiste = True
    Do Until rs.EOF
        inizioGara = rs.Fields("InizioPrevisto").Value
        fineGara = rs.Fields("FinePrevista").Value
        If IsNull(fineGara) Then mancantiTurno = mancantiTurno + 1
        codiceCategoria = Trim$(Nz(rs.Fields("Categoria").Value, ""))
        Categoria = CategoriaTiming(codiceCategoria)
        If Len(Categoria) > 0 And UCase$(codiceCategoria) <> "D" Then categoriaDistintiva = True
        Sesso = rs.Fields("Sesso").Value
        If Not SessoMistoTiming(Sesso) Then tutteMiste = False
        ScriviRigaTiming foglio, riga, Nz(rs.Fields("GaraNum").Value, ""), _
            Nz(rs.Fields("Disciplina").Value, ""), Nz(Sesso, ""), _
            Categoria, Nz(rs.Fields("NumeroSerie").Value, ""), _
            IIf(modificabile, Empty, OrarioTiming(inizioGara, inizioTurno)), _
            IIf(modificabile, Empty, OrarioTiming(fineGara, inizioTurno))
        If modificabile Then
            ScriviOrariGaraExcel foglio, riga, inizioTurno, inizioGara, fineGara, _
                rigaPrimaFine, ultimaFine, rigaUltimoInizio, ultimoInizio
            ScriviProgressivoBatterie foglio, riga, CLng(rs.Fields("IdGaraLocalità").Value), _
                ultimaSerieGara, progressiviSerie, serieRaggiunte
        End If
        nGare = nGare + 1
        riga = riga + 1
        rs.MoveNext
    Loop
    rs.Close
    mancanti = mancanti + mancantiTurno

    If modificabile Then
        RigaEstesa foglio, 3, "Celle azzurre: inserire la fine rilevata e il progressivo batterie dalla prechiamata."
        If nGare > 0 Then
            foglio.Range("G5").Formula = "=IF(COUNT(O7:O" & (riga - 1) & ")=0,"""",MAX(O7:O" & (riga - 1) & "))"
            foglio.Range("J5").Formula = "=IF(COUNT(F5:G5)=2,G5-F5,"""")"
            foglio.Range("L5").Formula = "=P" & (riga - 1)
        End If
    Else
        If Not IsNull(inizioTurno) And Not IsNull(fineTurno) Then _
            durata = "   |   Durata " & DurataTiming(DateDiff("s", inizioTurno, fineTurno))
        RigaEstesa foglio, primaRiga + 1, "Inizio turno " & OrarioTiming(inizioTurno, inizioTurno) & _
            "   |   Fine prevista " & OrarioTiming(fineTurno, inizioTurno) & durata, 15
    End If
    stato = nGare & " gare   |   " & nSerie & " serie cronologiche   |   " & nPause & " pause"
    If mancantiTurno > 0 Then stato = stato & "   |   " & mancantiTurno & " gare senza fine prevista"
    If nDaRiposizionare > 0 Then stato = stato & "   |   " & nDaRiposizionare & " pause da riposizionare"
    If modificabile Then
        RigaEstesa foglio, 4, "All'esportazione   |   " & stato
    ElseIf mancantiTurno > 0 And nDaRiposizionare > 0 Then
        RigaEstesa foglio, primaRiga + 2, stato, 28, True
    Else
        RigaEstesa foglio, primaRiga + 2, stato, 15
    End If
    If nGare > 0 Then
        StileRigheTiming foglio, rigaIntestazione + 1, riga - 1, ultimaColonna, altezzaRiga
        If modificabile Then
            foglio.Range("H7:H" & (riga - 1)).Interior.Color = RGB(219, 235, 249)
            foglio.Range("M7:M" & (riga - 1)).Interior.Color = RGB(219, 235, 249)
            foglio.Columns("C").Hidden = tutteMiste
        ElseIf tutteMiste And Not categoriaDistintiva Then
            foglio.Range("C" & rigaIntestazione & ":D" & (riga - 1)).ClearContents
            foglio.Range("B" & rigaIntestazione & ":D" & (riga - 1)).Merge True
        ElseIf tutteMiste Then
            foglio.Range("C" & rigaIntestazione & ":C" & (riga - 1)).ClearContents
            foglio.Range("B" & rigaIntestazione & ":C" & (riga - 1)).Merge True
        ElseIf Not categoriaDistintiva Then
            foglio.Range("D" & rigaIntestazione & ":D" & (riga - 1)).Value2 = _
                foglio.Range("C" & rigaIntestazione & ":C" & (riga - 1)).Value2
            foglio.Range("C" & rigaIntestazione & ":C" & (riga - 1)).ClearContents
            foglio.Range("B" & rigaIntestazione & ":C" & (riga - 1)).Merge True
        End If
    End If
    If nPause + nDaRiposizionare > 0 Then
        Set rs = db.OpenRecordset("SELECT [Voce], [InizioPrevisto], [FinePrevista], [DurataSec], [Nota] " & _
            "FROM [PTSequenza] WHERE " & filtro & " AND [Tipo]='Pausa' ORDER BY [Ordine]", SnapshotDAO)
        If modificabile Then
            ScriviRigaTiming foglio, riga + 1, "", "Pause all'esportazione", "", "", "Durata", "Inizio prev.", "Fine prev."
        Else
            ScriviRigaTiming foglio, riga + 1, "", "Pausa", "", "", "Durata", "Inizio prev.", "Fine prev."
        End If
        StileIntestazione foglio, riga + 1, "G", altezzaIntestazione
        If Not modificabile Then foglio.Rows(riga).RowHeight = 5
        riga = riga + 2
        primaPausa = riga
        Do Until rs.EOF
            stato = Nz(rs.Fields("Voce").Value, "")
            If Len(Nz(rs.Fields("Nota").Value, "")) > 0 Then stato = stato & " (" & rs.Fields("Nota").Value & ")"
            If modificabile Then
                ScriviRigaTiming foglio, riga, "", stato, "", "", Empty, Empty, Empty
                foglio.Cells(riga, 5).NumberFormat = "[h]:mm:ss"
                If Not IsNull(rs.Fields("DurataSec").Value) Then _
                    foglio.Cells(riga, 5).Value2 = CDbl(rs.Fields("DurataSec").Value) / 86400#
                ScriviDataExcel foglio.Cells(riga, 6), rs.Fields("InizioPrevisto").Value
                ScriviDataExcel foglio.Cells(riga, 7), rs.Fields("FinePrevista").Value
            Else
                ScriviRigaTiming foglio, riga, "", stato, "", "", DurataTiming(rs.Fields("DurataSec").Value), _
                    OrarioTiming(rs.Fields("InizioPrevisto").Value, inizioTurno), _
                    OrarioTiming(rs.Fields("FinePrevista").Value, inizioTurno)
            End If
            riga = riga + 1
            rs.MoveNext
        Loop
        rs.Close
        StileRigheTiming foglio, primaPausa, riga - 1, "G", altezzaRiga
    End If
    If modificabile Then
        If Not categoriaDistintiva Then foglio.Columns("D").Hidden = True
    Else
        ultimaRiga = riga - 1
    End If
End Sub

Private Sub PreparaOrariExcel(ByVal foglio As Object, ByVal inizioTurno As Variant)
    foglio.Columns("E").NumberFormat = "0"
    foglio.Columns("F:H").ColumnWidth = 16
    foglio.Columns("F:H").NumberFormat = "hh:mm"
    foglio.Columns("I:K").ColumnWidth = 16
    foglio.Columns("I:K").NumberFormat = "[h]:mm:ss"
    foglio.Columns("L:M").ColumnWidth = 21
    foglio.Columns("L:M").NumberFormat = "0"
    foglio.Columns("N").ColumnWidth = 24
    foglio.Columns("N").NumberFormat = "+0;-0;0"
    foglio.Columns("H:N").Font.Name = "Calibri"
    foglio.Columns("H:N").Font.Size = 12
    foglio.Columns("O:P").Hidden = True
    foglio.Range("E5").Value2 = "Turno"
    foglio.Range("E5:N5").Font.Bold = True
    ScriviDataExcel foglio.Range("F5"), inizioTurno
    foglio.Range("H6").Value2 = "Fine effettiva"
    foglio.Range("I6").Value2 = "Durata gara"
    foglio.Range("J6").Value2 = "Tempo progr."
    foglio.Range("K6").Value2 = "Attesa prima"
    foglio.Range("L6").Value2 = "Batterie progr."
    foglio.Range("M6").Value2 = "Batterie progr. eff."
    foglio.Range("N6").Value2 = "Scostamento batterie"
    foglio.Range("P6").Value2 = 0
End Sub

Private Sub ScriviDataExcel(ByVal cella As Object, ByVal orario As Variant)
    If Not IsNull(orario) Then cella.Value2 = CDbl(orario)
End Sub

Private Sub ScriviOrariGaraExcel(ByVal foglio As Object, ByVal riga As Long, ByVal inizioTurno As Variant, _
        ByVal inizioGara As Variant, ByVal fineGara As Variant, ByRef rigaPrimaFine As Long, _
        ByRef ultimaFine As Variant, ByRef rigaUltimoInizio As Long, ByRef ultimoInizio As Variant)
    Dim riferimento As String, espressione As String, Base As Variant
    Dim inizio As String, previsione As String, effettiva As String, baseData As String
    Dim nuovoGruppo As Boolean
    If Not IsNull(inizioGara) Then
        ' Le gare accorpate possono condividere una partenza. In tal caso
        ' l'inizio resta collegato alla partenza anziché alla fine dell'altra gara.
        If rigaPrimaFine > 0 And ultimaFine <= inizioGara Then
            riferimento = "O" & rigaPrimaFine & ":O" & (riga - 1)
            espressione = "MAX(" & riferimento & ")"
            Base = ultimaFine
            nuovoGruppo = True
        ElseIf rigaUltimoInizio > 0 And ultimoInizio <= inizioGara Then
            riferimento = "F" & rigaUltimoInizio
            Base = ultimoInizio
        ElseIf Not IsNull(inizioTurno) And inizioTurno <= inizioGara Then
            riferimento = "$F$5"
            Base = inizioTurno
        End If
        If Len(riferimento) > 0 Then
            If Len(espressione) = 0 Then espressione = riferimento
            foglio.Cells(riga, 11).Value2 = DateDiff("s", Base, inizioGara) / 86400#
            foglio.Cells(riga, 6).Formula = "=IF(COUNT(" & riferimento & ")>0," & espressione & _
                "+K" & riga & ","""")"
        Else
            ScriviDataExcel foglio.Cells(riga, 6), inizioGara
        End If
        rigaUltimoInizio = riga
        ultimoInizio = inizioGara
        If Not IsNull(fineGara) Then foglio.Cells(riga, 9).Value2 = DateDiff("s", inizioGara, fineGara) / 86400#
    ElseIf Not IsNull(fineGara) Then
        ScriviDataExcel foglio.Cells(riga, 7), fineGara
    End If
    If IsNull(fineGara) Or Not IsNull(inizioGara) Then
        foglio.Cells(riga, 7).Formula = "=IF(COUNT(F" & riga & ",I" & riga & ")=2,F" & riga & _
            "+I" & riga & ","""")"
    End If
    inizio = "F" & riga
    previsione = "G" & riga
    effettiva = "H" & riga
    baseData = "IF(ISNUMBER(" & previsione & ")," & previsione & _
        ",IF(ISNUMBER(" & inizio & ")," & inizio & ",N($F$5)))"
    ' Si usa la fine rilevata, quando presente. Se è stata digitata
    ' solo l'ora, si sceglie il giorno più vicino alla previsione.
    foglio.Cells(riga, 15).Formula = "=IF(ISNUMBER(" & effettiva & "),IF(" & effettiva & ">=1," & _
        effettiva & "," & effettiva & "+MAX(0,INT(" & baseData & "-" & effettiva & "+0.5)))," & _
        "IF(ISNUMBER(" & previsione & ")," & previsione & ",""""))"
    foglio.Cells(riga, 10).Formula = "=IF(COUNT($F$5,O" & riga & ")=2,O" & riga & "-$F$5,"""")"
    If Not IsNull(fineGara) Then
        If nuovoGruppo Or rigaPrimaFine = 0 Then rigaPrimaFine = riga
        If nuovoGruppo Or IsEmpty(ultimaFine) Or fineGara >= ultimaFine Then ultimaFine = fineGara
    End If
End Sub

Private Function UltimeSerieTiming(ByVal db As Object, ByVal filtro As String) As Object
    Dim rs As Object, serie As Object
    Set serie = CreateObject("Scripting.Dictionary")
    Set rs = db.OpenRecordset("SELECT [IdGara], Max([SerieCrono]) AS UltimaSerie FROM [PTPosizioni] WHERE " & _
        filtro & " GROUP BY [IdGara]", SnapshotDAO)
    Do Until rs.EOF
        serie.Add CLng(rs.Fields("IdGara").Value), CLng(rs.Fields("UltimaSerie").Value)
        rs.MoveNext
    Loop
    rs.Close
    Set UltimeSerieTiming = serie
End Function

Private Sub ScriviProgressivoBatterie(ByVal foglio As Object, ByVal riga As Long, ByVal IdGara As Long, _
        ByVal ultimaSerieGara As Object, ByVal progressiviSerie As Object, ByRef serieRaggiunte As Long)
    Dim SerieCrono As Long, progressivo As Long, incremento As Long, precedente As String
    precedente = "P" & (riga - 1)
    If ultimaSerieGara.Exists(IdGara) Then
        SerieCrono = ultimaSerieGara(IdGara)
        If progressiviSerie.Exists(SerieCrono) Then
            progressivo = progressiviSerie(SerieCrono)
            ' Una partenza condivisa o già raggiunta non incrementa il totale.
            If progressivo > serieRaggiunte Then
                incremento = progressivo - serieRaggiunte
                serieRaggiunte = progressivo
            End If
            foglio.Cells(riga, 12).Formula = "=" & precedente & "+" & incremento
            ' Il confronto conserva il progressivo originario del programma.
            foglio.Cells(riga, 14).Formula = "=IF(ISNUMBER(M" & riga & "),M" & riga & _
                "-" & serieRaggiunte & ","""")"
        End If
    End If
    foglio.Cells(riga, 16).Formula = "=IF(ISNUMBER(M" & riga & "),M" & riga & _
        ",IF(ISNUMBER(L" & riga & "),L" & riga & "," & precedente & "))"
End Sub

Private Function SqlGareTiming(ByVal IdManifestazione As Long, ByVal Turno As Long) As String
    SqlGareTiming = "SELECT G.GaraNum, Nz(D.Descrizione,G.IdGara) AS Disciplina, G.Sesso, G.Categoria, " & _
        "N.NumeroSerie, G.[IdGaraLocalità], O.InizioPrevisto, O.FinePrevista " & _
        "FROM (([GareLocalità] AS G LEFT JOIN qryPTStampaOrariGara AS O ON " & _
        "(G.[IdLocalità]=O.IdManifestazione) AND (G.Turno=O.Turno) AND (G.[IdGaraLocalità]=O.IdGara)) " & _
        "LEFT JOIN qryPTInizioGara AS N ON (G.[IdLocalità]=N.IdManifestazione) AND " & _
        "(G.Turno=N.Turno) AND (G.[IdGaraLocalità]=N.IdGara)) " & _
        "LEFT JOIN Distanze AS D ON G.IdGara=D.IdGara " & _
        "WHERE G.[IdLocalità]=" & IdManifestazione & " AND G.Turno=" & Turno & _
        " AND G.Livello IN ('B','D','S','F') ORDER BY G.GaraNum, G.[IdGaraLocalità];"
End Function

Private Sub PreparaTiming(ByVal foglio As Object, ByVal Turno As Long, _
        ByVal localita As String, ByVal giorno As Variant, ByVal AperturaVasca As Variant)
    Dim Titolo As String
    foglio.Columns("A").ColumnWidth = 6
    foglio.Columns("B").ColumnWidth = 38
    foglio.Columns("C").ColumnWidth = 8
    foglio.Columns("D").ColumnWidth = 23
    foglio.Columns("E").ColumnWidth = 10
    foglio.Columns("F:G").ColumnWidth = 15
    With foglio.Range("A:G")
        .NumberFormat = "@"
        .Font.Name = "Calibri"
        .Font.Size = 12
        .VerticalAlignment = -4160
    End With
    foglio.Columns("B").WrapText = True
    foglio.Columns("D").WrapText = True
    RigaEstesa foglio, 1, "Timing previsto — Turno " & Turno
    foglio.Range("A1").Font.Bold = True
    foglio.Range("A1").Font.Size = 19
    foglio.Rows(1).RowHeight = 32
    Titolo = localita
    If Not IsNull(giorno) Then Titolo = Titolo & "  |  " & Format$(giorno, "dd/mm/yyyy")
    If Not IsNull(AperturaVasca) Then Titolo = Titolo & "  |  Apertura vasca " & Format$(AperturaVasca, "hh:nn")
    RigaEstesa foglio, 2, Titolo
End Sub

Private Sub PreparaTimingPDF(ByVal foglio As Object, ByVal localita As String)
    With foglio.Range("A:G")
        .NumberFormat = "@"
        .Font.Name = "Calibri"
        .Font.Size = 11
        .VerticalAlignment = -4160
    End With
    foglio.Columns("A").ColumnWidth = 5
    foglio.Columns("B").ColumnWidth = 28
    foglio.Columns("C").ColumnWidth = 7
    foglio.Columns("D").ColumnWidth = 20
    foglio.Columns("E").ColumnWidth = 10
    foglio.Columns("F:G").ColumnWidth = 12
    foglio.Columns("B").WrapText = True
    foglio.Columns("D").WrapText = True
    RigaEstesa foglio, 1, "Previsione tempi gara", 24
    foglio.Range("A1").Font.Bold = True
    foglio.Range("A1").Font.Size = 17
    RigaEstesa foglio, 2, localita, 28, True
End Sub

Private Sub ScriviTestataTurnoPDF(ByVal foglio As Object, ByVal riga As Long, _
        ByVal Turno As Long, ByVal giorno As Variant, ByVal AperturaVasca As Variant)
    Dim Titolo As String
    Titolo = "Turno " & Turno
    If Not IsNull(giorno) Then Titolo = Titolo & "  |  " & Format$(giorno, "dd/mm/yyyy")
    If Not IsNull(AperturaVasca) Then Titolo = Titolo & "  |  Apertura vasca " & Format$(AperturaVasca, "hh:nn")
    foglio.Rows(riga - 1).RowHeight = 7
    RigaEstesa foglio, riga, Titolo, 19
    With foglio.Range("A" & riga & ":G" & riga)
        .Font.Bold = True
        .Font.Size = 12
        .Interior.Color = RGB(219, 235, 249)
    End With
End Sub

Private Sub RigaEstesa(ByVal foglio As Object, ByVal riga As Long, ByVal testo As String, _
        Optional ByVal altezza As Double = 19, Optional ByVal aCapo As Boolean = False)
    With foglio.Range("A" & riga & ":G" & riga)
        .Merge
        .Cells(1, 1).Value2 = testo
        .WrapText = aCapo
        .RowHeight = altezza
    End With
End Sub

Private Sub ScriviRigaTiming(ByVal foglio As Object, ByVal riga As Long, _
        ByVal a As Variant, ByVal b As Variant, ByVal c As Variant, ByVal d As Variant, _
        ByVal e As Variant, ByVal f As Variant, ByVal g As Variant)
    Dim valori(1 To 1, 1 To 7) As Variant
    valori(1, 1) = a
    valori(1, 2) = b
    valori(1, 3) = c
    valori(1, 4) = d
    valori(1, 5) = e
    valori(1, 6) = f
    valori(1, 7) = g
    foglio.Range("A" & riga & ":G" & riga).Value2 = valori
End Sub

Private Sub StileIntestazione(ByVal foglio As Object, ByVal riga As Long, _
        ByVal ultimaColonna As String, ByVal altezza As Double)
    With foglio.Range("A" & riga & ":" & ultimaColonna & riga)
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(36, 61, 83)
        .RowHeight = altezza
    End With
End Sub

Private Sub StileRigheTiming(ByVal foglio As Object, ByVal prima As Long, ByVal ultima As Long, _
        ByVal ultimaColonna As String, ByVal altezzaMinima As Double)
    Dim riga As Long, altezza As Double
    If ultima < prima Then Exit Sub
    foglio.Range("A" & prima & ":" & ultimaColonna & ultima).Rows.AutoFit
    For riga = prima To ultima
        If (riga - prima) Mod 2 = 0 Then
            foglio.Range("A" & riga & ":" & ultimaColonna & riga).Interior.Color = RGB(234, 240, 246)
        End If
        altezza = foglio.Rows(riga).RowHeight
        If altezza < altezzaMinima Then foglio.Rows(riga).RowHeight = altezzaMinima
    Next riga
End Sub

Private Sub ImpostaPaginaTiming(ByVal foglio As Object, ByVal ultima As Long)
    With foglio.PageSetup
        .PaperSize = xlA4
        .Orientation = xlVerticale
        .LeftMargin = 25
        .RightMargin = 25
        .TopMargin = 27
        .BottomMargin = 30
        .FooterMargin = 12
        .PrintArea = "A1:G" & ultima
        .PrintTitleRows = "$1:$2"
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = False
        .CenterFooter = "Pag. &P di &N"
    End With
End Sub

Private Function SessoMistoTiming(ByVal Sesso As Variant) As Boolean
    Select Case UCase$(Trim$(Nz(Sesso, "")))
        Case "X", "Z"
            SessoMistoTiming = True
    End Select
End Function

Private Function CategoriaTiming(ByVal Categoria As Variant) As String
    CategoriaTiming = Trim$(Nz(Categoria, ""))
    Select Case UCase$(CategoriaTiming)
        Case "D"
            CategoriaTiming = "Tutte le Categorie"
        Case "*", "-----"
            CategoriaTiming = vbNullString
    End Select
End Function

Private Function OrarioTiming(ByVal valore As Variant, ByVal inizioTurno As Variant) As String
    Dim giorni As Long
    If IsNull(valore) Then
        OrarioTiming = "—"
        Exit Function
    End If
    OrarioTiming = Format$(valore, "hh:nn")
    If Not IsNull(inizioTurno) Then
        giorni = DateDiff("d", inizioTurno, valore)
        If giorni > 0 Then OrarioTiming = OrarioTiming & " (+" & giorni & "g)"
    End If
End Function

Private Function DurataTiming(ByVal valore As Variant) As String
    Dim secondi As Long
    If IsNull(valore) Then
        DurataTiming = "—"
        Exit Function
    End If
    secondi = CLng(valore)
    DurataTiming = Format$(secondi \ 3600, "00") & ":" & _
        Format$((secondi Mod 3600) \ 60, "00") & ":" & Format$(secondi Mod 60, "00")
End Function
