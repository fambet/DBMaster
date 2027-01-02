Attribute VB_Name = "Nuoto"
Option Compare Database   'Utilizza il tipo di ordinamento del database per i confronti fra stringhe
Option Explicit
Option Private Module
Public PercorsoDatabase
Public NomeDatabase
Public UltimaGara As Boolean
Public SchedaRisultati As String
Public TipoStampa
Public CodiceFittizio
Public Premiazioni As Boolean
Public StampaPassaggi As Boolean
Public flgStampaClGruppiCat As Boolean
Public provinceToscane As String
' 27/12/2026: gare, iscritti e squadre all'ultimo riempimento di IndiceGare (vedi FirmaElencoGare)
Private mFirmaElencoGare As String

'Public Type ultimadatalocalita
    'UltimaDataStagione As String
    'UltimaLocalita As String
'End Type
Public Function ShowFolder(hWnd As Long) As String
Dim bInf As BROWSEINFO
On Error GoTo Err_btnFile_Click
    #If Win64 Then
        Dim retVal As LongLong, PathID As LongLong
    #Else
        Dim retVal As Long, PathID As Long
    #End If
    Dim RetPath As String, Offset As Integer
    Dim PercorsoFileRete As String

    ' impostazione degli elementi della struttura
    bInf.hOwner = hWnd
    bInf.lpszTitle = " Elenco Cartelle"
    bInf.ulFlags = BIF_RETURNONLYFSDIRS

    ' Mostra il "Browse For Folder" dialog
    PathID = SHBrowseForFolder(bInf)
    RetPath = Space$(512)

    ' Recupero il path
    retVal = SHGetPathFromIDList(ByVal PathID, ByVal RetPath)

    If retVal Then
       Offset = InStr(RetPath, Chr$(0))
       ShowFolder = Left$(RetPath, Offset - 1)
    Else
        ShowFolder = ""
    End If
exit_btnFile_Click:
    Exit Function

Err_btnFile_Click:
    GestisciErrore "ShowFolder"   ' revisione: messaggio + registro + ripristino avvisi (era: MsgBox Err.Description)
    Resume exit_btnFile_Click
End Function
Public Function ShowFile(frm As Form, fb As OPENFILENAME, Optional NomeFile As String, Optional estensione As String)
    Dim fName As String
    Dim Posizione As Integer
    Dim result As Long
    Dim path As String
    path = PercorsoDatabase
    'If Not IsNull(NomeFile) Then
        'Posizione = InStr(1, NomeFile, ".", vbTextCompare) + 1
        'Estensione = Mid(NomeFile, Posizione, 3)
    'End If
    With fb
        '.lStructSize = Len(fb)                      'Size of the structure
        .hwndOwner = frm.hWnd                       'Handle to window opening the dialog
        .hInstance = 0                              'Handle to calling instance (not needed)
        .lpstrFilter = "Tutti i Files (*.*)" & vbNullChar & "*.*" & vbNullChar _
                        & "Files di Access (*.mdb)" & vbNullChar & "*.mdb" & vbNullChar _
                        & "XLS Files (*.xls)" & vbNullChar & "*.xls" & vbNullChar _
                        & "Files Immagini(*.JPG,*.TIF,*.BMP,*.GIF)" & vbNullChar & "*.jpg;*.bmp;*.tif;*.gif" & vbNullChar _
                        & "Files Testo(*.TXT,*.CSV)" & vbNullChar & "*.txt;*.csv" & vbNullChar _
                        & "Files dati(*.DAT)" & vbNullChar & "*.dat" & vbNullChar _
                        & "Files compressi(*.zip)" & vbNullChar & "*.zip" & vbNullChar _
                        & "Files compressi(*.pdf)" & vbNullChar & "*.pdf" & vbNullChar

        '.lpstrCustomFilter is ignored -- unused string
        .nMaxCustomFilter = 0
        Select Case estensione
            Case "mdb"
                .nFilterIndex = 2
            Case "xls"
                .nFilterIndex = 3
            Case "jpg"
                .nFilterIndex = 4
            Case "txt,csv"
                .nFilterIndex = 5
            Case "dat"
                .nFilterIndex = 6
            Case "zip"
                .nFilterIndex = 7
            Case "pdf"
                .nFilterIndex = 8
            Case Else
                .nFilterIndex = 1
        End Select
        '.nFilterIndex = 1                           'Default filter is the first one (Text Files, in this case)
        .lpstrFile = NomeFile & Space(254) & vbNullChar        'No default filename. Also make room for received path and _
                                                     filename of the user's selection.
        #If VBA7 Then
            .nMaxFile = LenB(.lpstrFile) - 1
            .lStructSize = LenB(fb)
        #Else
            .nMaxFile = Len(.lpstrFile)
            .lStructSize = Len(fb)
        #End If
        '.nMaxFile = Len(.lpstrFile)
        .lpstrFileTitle = "Scelta file" & vbNullChar 'Space(256) & vbNullChar   'Make room for filename of the user's selection
        .nMaxFileTitle = Len(.lpstrFileTitle)
        .lpstrInitialDir = path & vbNullChar        'Initial directory is C:\
        .lpstrTitle = "Scelta File" & vbNullChar    'Title of file dialog
        .flags = OFN_PATHMUSTEXIST Or OFN_FILEMUSTEXIST Or OFN_HIDEREADONLY
        .nFileOffset = 0                            'The rest of the options aren't needed.
        .nFileExtension = 0
        .lpstrDefExt = 0 '.nFilterIndex 'Right(.lpstrFilter, 5) 'is ignored -- unused string
        .lCustData = 0
        .lpfnHook = 0
        '.lpTemplateName is ignored -- unused string
    End With
    ShowFile = GetOpenFileName(fb)
End Function
Function AggiornamentoStaffette(CodiceAtleta As String)
    Dim db As Object
    Dim qdfStaffette As Object
    Dim rcsStaffette As Object
    Dim Età1 As Integer
    Dim Età2 As Integer
    Dim Età3 As Integer
    Dim Età4 As Integer
    Dim Età As Integer
    Set db = CurrentDb()
    Set qdfStaffette = db.QueryDefs("QryPerAggStaffette")
    qdfStaffette.Parameters("[Forms]![ImpostaLocalitàMeeting]![CercaLocalità]") = [Forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    qdfStaffette.Parameters("CodiceAtleta1Imp") = CodiceAtleta
    qdfStaffette.Parameters("CodiceAtleta2Imp") = CodiceAtleta
    qdfStaffette.Parameters("CodiceAtleta3Imp") = CodiceAtleta
    qdfStaffette.Parameters("CodiceAtleta4Imp") = CodiceAtleta
    Set rcsStaffette = qdfStaffette.OpenRecordset()
    If Not rcsStaffette.EOF Then
        Età1 = DLookup("Stagione", "Stagione") - rcsStaffette!AnnoNascita1
        Età2 = DLookup("Stagione", "Stagione") - rcsStaffette!AnnoNascita2
        Età3 = DLookup("Stagione", "Stagione") - rcsStaffette!AnnoNascita3
        Età4 = DLookup("Stagione", "Stagione") - rcsStaffette!AnnoNascita4
        Età = Età1 + Età2 + Età3 + Età4
        Do Until rcsStaffette.EOF
            rcsStaffette.Edit
            Select Case Età 'RcsStaffette!EtàStaffetta
                Case 80 To 119
                    rcsStaffette!CategoriaStaffetta = 119
                Case 120 To 159
                    rcsStaffette!CategoriaStaffetta = 159
                Case 160 To 199
                    rcsStaffette!CategoriaStaffetta = 199
                Case 200 To 239
                    rcsStaffette!CategoriaStaffetta = 239
                Case 240 To 279
                    rcsStaffette!CategoriaStaffetta = 279
                Case 280 To 319
                    rcsStaffette!CategoriaStaffetta = 319
                Case 320 To 359
                    rcsStaffette!CategoriaStaffetta = 359
                Case 360 To 399
                    rcsStaffette!CategoriaStaffetta = 399
            End Select
            rcsStaffette.Update
            rcsStaffette.MoveNext
        Loop
    End If
End Function
Function StatisticaFinale()
    DoCmd.OpenReport "Statistica", A_PREVIEW
End Function
Function StampaResoConto()
    On Error Resume Next
    Dim Scheda1 As Form
    Set Scheda1 = Screen.ActiveForm
    If Err > 0 Then
        DoCmd.OpenForm "StampaResoConto"
    Else
        DoCmd.OpenForm "StampaResoConto", , , , , , Scheda1.Name
        Scheda1.Visible = False
    End If
End Function

Function AnagraficaSocietà()
    On Error Resume Next
    Dim Scheda1 As Form
    Set Scheda1 = Screen.ActiveForm
    If Err > 0 Then
        DoCmd.OpenForm "Società"
    Else
        DoCmd.OpenForm "Società", , , , , , Scheda1.Name
        Scheda1.Visible = False
    End If
End Function
Function RisultatiParziali()
    On Error Resume Next
    TipoStampa = 1
    Dim risposta As Integer
    Dim Scheda1 As Form
    Set Scheda1 = Screen.ActiveForm
    'Risposta = RisultatiTxt()
    'Risposta = RisultatiHtml()
    If Err > 0 Then
        DoCmd.OpenForm "StampaRiepilogoRisultati"
    Else
        DoCmd.OpenForm "StampaRiepilogoRisultati", , , , , , Scheda1.Name
        Scheda1.Visible = False
    End If
End Function
Function RisultatiFinali()
    On Error Resume Next
    TipoStampa = 3
    Dim risposta As Integer
    Dim Scheda1 As Form
    Set Scheda1 = Screen.ActiveForm
    'Risposta = RisultatiTxt()
    'Risposta = RisultatiHtml()
    If Err > 0 Then
        DoCmd.OpenForm "StampaRiepilogoRisultati"
    Else
        DoCmd.OpenForm "StampaRiepilogoRisultati", , , , , , Scheda1.Name
        Scheda1.Visible = False
    End If
End Function
Function OrdinamentoIdGara()
    Dim db As Object
    Dim RcsDistanze As Object
    Dim qdfOrdinamento As Object
    Dim rcsOrdinamento As Object
    Dim i As Integer
    Set db = CurrentDb()
    db.Execute "Delete * From DistanzeTemp"
    Set RcsDistanze = db.OpenRecordset("DistanzeTemp")
    Set qdfOrdinamento = db.QueryDefs("QryOrdinamentoIdgara")
    qdfOrdinamento.Parameters("LocalitàImp") = Forms!ImpostaLocalitàMeeting!CercaLocalità
    Set rcsOrdinamento = qdfOrdinamento.OpenRecordset()
    Do Until rcsOrdinamento.EOF
        i = i + 1
        RcsDistanze.AddNew
        RcsDistanze!IdGara = rcsOrdinamento!IdGara
        RcsDistanze!GaraNum = i
        RcsDistanze.Update
        Set rcsOrdinamento = qdfOrdinamento.OpenRecordset()
    Loop
End Function
Function OrdinamentoIdGaraPerPG()
    Dim db As Object
    Dim RcsDistanze As Object
    Dim qdfOrdinamento As Object
    Dim rcsOrdinamento As Object
    Dim i As Integer
    Set db = CurrentDb()
    db.Execute "Delete * From DistanzeTempPG"
    Set RcsDistanze = db.OpenRecordset("DistanzeTempPG")
    Set qdfOrdinamento = db.QueryDefs("QryOrdinamentoIdgaraPG")
    qdfOrdinamento.Parameters("LocalitàImp") = Forms!ImpostaLocalitàMeeting!CercaLocalità
    Set rcsOrdinamento = qdfOrdinamento.OpenRecordset()
    Do Until rcsOrdinamento.EOF
        i = i + 1
        RcsDistanze.AddNew
        RcsDistanze!IdGara = rcsOrdinamento!IdGara
        RcsDistanze!Turno = rcsOrdinamento!Turno
        RcsDistanze!GaraNum = i
        RcsDistanze.Update
        Set rcsOrdinamento = qdfOrdinamento.OpenRecordset()
    Loop
End Function
Function Importaiscrizioni()
    On Error Resume Next
    Dim Scheda1 As Form
    Set Scheda1 = Screen.ActiveForm
    If Err > 0 Then
        DoCmd.OpenForm "ImportaIscrizioni"
    Else
        DoCmd.OpenForm "ImportaIscrizioni", , , , , , Scheda1.Name
        Scheda1.Visible = False
    End If
    Forms!Importaiscrizioni!tipoimportazione = 1
End Function
Function CorreggiInizialiMaiuscole()
    Dim db As Object
    Dim tabella As Object
    Dim lunghezza As Integer
    Dim valore As String
    Dim ValoreFinale As String
    Dim i As Integer
    Dim Controllo As String

    Set db = CurrentDb
    Set tabella = db.OpenRecordset("MeetingAtleti")
    Do Until tabella.EOF
        Controllo = tabella!Atleta
        If Not IsNull(Controllo) Then
            lunghezza = Len(Controllo)
            valore = UCase(mID$(Controllo, 1, 1))
            ValoreFinale = ValoreFinale & valore
            For i = 2 To lunghezza
                valore = mID$(Controllo, i, 1)
                If valore = Chr$(146) Then 'Apostrofo
                    ValoreFinale = ValoreFinale & valore
                    i = i + 1
                    valore = UCase(mID$(Controllo, i, 1))
                    ValoreFinale = ValoreFinale & valore
                    i = i + 1
                    valore = mID$(Controllo, i, 1)
                End If

                If valore = Chr$(94) Then 'carattere tegolino per mantenere uguale il carattere seguente
                    i = i + 1
                    valore = mID$(Controllo, i, 1)
                    Do Until valore = Chr$(94) ' mantiene uguali i caratteri compresi fra 2 tegolini
                        ValoreFinale = ValoreFinale & valore
                        i = i + 1
                        valore = mID$(Controllo, i, 1)
                    Loop
                    i = i + 1
                    valore = mID$(Controllo, i, 1)
                End If

                If valore <> Chr$(32) Then 'spazio
                    valore = LCase(mID$(Controllo, i, 1))
                    ValoreFinale = ValoreFinale & valore
                Else
                    ValoreFinale = ValoreFinale & valore
                    Do While valore = Chr$(32)
                        i = i + 1
                        valore = UCase(mID$(Controllo, i, 1))
                    Loop
                    If valore = Chr$(94) Then
                        i = i + 1
                        valore = mID$(Controllo, i, 1)
                        Do Until valore = Chr$(94)
                            ValoreFinale = ValoreFinale & valore
                            i = i + 1
                            valore = mID$(Controllo, i, 1)
                        Loop
                        i = i + 1
                        valore = mID$(Controllo, i, 1)
                    End If
                    ValoreFinale = ValoreFinale & valore
                End If
                If valore = Chr$(40) Then
                    Do Until valore = Chr$(41)
                        i = i + 1
                        valore = UCase(mID$(Controllo, i, 1))
                        Do While valore = Chr$(32)
                            i = i + 1
                            valore = UCase(mID$(Controllo, i, 1))
                        Loop
                        ValoreFinale = ValoreFinale & valore
                    Loop
                End If
            Next i
            tabella.Edit
            tabella!Atleta = ValoreFinale
            tabella.Update
            ValoreFinale = ""
        End If
        tabella.MoveNext
    Loop

End Function
Function StampaSuFile(NomeReport As String, NomeFile As String)
    DoCmd.OutputTo acOutputReport, NomeReport, acFormatRTF, NomeFile, False
End Function
Function StampaRisultati(GaraNum As Long, Id As Long)
    Dim db As Object
    Dim RisultatiQ As Object
    Dim Risultati As Object
    Dim QdfPunteggi As Object
    Dim Temp As Single
    Dim i As Integer
    Dim x As Integer
    Dim DocName As String
    Dim risposta As Integer
    Dim Sesso As String
    Dim Messaggio As String
    Dim GruppoTemp As Integer
    Dim CategoriaTemp As String
    Dim SessoTemp As String
    Dim QdfCalcolaPunteggio As Object
    Dim QdfPariMerito As Object
    Dim RcsPariMerito As Object
    Dim QdfAggPuntiPariMerito As Object
    Dim PunteggioTemp As Single
    Dim PunteggioTemp2 As Single
    Dim GraduatoriaMax As Integer
    Dim RaggruppamentoClassificaTemp As Integer
    Dim qdefCalcolaPunteggioJolly As Object

    DoCmd.SetWarnings False
    DoCmd.Echo False
    DoCmd.OpenQuery "cmdResetPrimatiAnomaliGare"
    GraduatoriaMax = Nz(DMax("Graduatoria", "Punteggi", "IdLocalità = " & Forms!ImpostaLocalitàMeeting!CercaLocalità), 0)
    Set db = CurrentDb()

    DoCmd.SetWarnings False
    If Forms!inizio!Comitato = "FIN" Then
        If Forms!LocalitàDati.TipoCampionato = 2 Then
            DoCmd.OpenQuery "cmdAggFuoriGaraRegionali"
        Else
            'DoCmd.OpenQuery "cmdAggFuoriGaraRegionaliReset"
            DoCmd.OpenQuery "cmdAggFuoriGara"
        End If
    End If
    Set RisultatiQ = db.QueryDefs("QryRisultati2")
    RisultatiQ.Parameters("GaraImp") = Id
    RisultatiQ.Parameters("[forms]![ImpostaLocalitàMeeting]![CercaLocalità]") = [Forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    Set Risultati = RisultatiQ.OpenRecordset()
    Do Until Risultati.EOF
        SessoTemp = Risultati!Sesso
        Do While Risultati!Sesso = SessoTemp
            CategoriaTemp = Risultati!Categoria
            Do While Risultati!Categoria = CategoriaTemp And SessoTemp = Risultati!Sesso
                RaggruppamentoClassificaTemp = Risultati!RaggruppamentoClassifica
                i = 1
                Temp = 0
                Do While Risultati!RaggruppamentoClassifica = RaggruppamentoClassificaTemp And CategoriaTemp = Risultati!Categoria And SessoTemp = Risultati!Sesso
                    If Not Risultati!PiazzManuale Then
                        If Risultati!TempoGara > Temp Then
                            x = i
                            Risultati.Edit
                            Risultati!Piazzamento = x
                            Risultati.Update
                            Temp = Risultati!TempoGara
                        Else
                            Risultati.Edit
                            Risultati!Piazzamento = x
                            Risultati.Update
                        End If
                    Else
                        Temp = Risultati!TempoGara
                        x = i
                    End If
                    i = i + 1
                    Risultati.MoveNext
                    If Risultati.EOF Then
                        Exit Do
                    End If
                Loop
                If Risultati.EOF Then
                    Exit Do
                End If
            Loop
            If Risultati.EOF Then
                Exit Do
            End If
        Loop
        If Risultati.EOF Then
            Exit Do
        End If
    Loop
    RisultatiQ.Close
    Risultati.Close
    DoCmd.Echo False
    DoCmd.SetWarnings False
    Call GraduatoriaVeterani(Id)
    If Forms!LocalitàDati!TipoPunteggio = 2 Then
        Set QdfCalcolaPunteggio = db.QueryDefs("QryCalcolaPunteggio")
        QdfCalcolaPunteggio.Parameters("GaraImp") = Id
        QdfCalcolaPunteggio.Execute
        QdfCalcolaPunteggio.Close

        Set QdfPunteggi = db.QueryDefs("QryCalcolaPunteggio2")
        QdfPunteggi.Parameters("GaraImp") = Id
        QdfPunteggi.Parameters("PiazzamentoImp") = DMax("Graduatoria", "Punteggi", "IdLocalità = " & Forms!ImpostaLocalitàMeeting!CercaLocalità) + 1
        QdfPunteggi.Parameters("PunteggioImp") = Forms!LocalitàDati!PunteggioMinimoGare
        QdfPunteggi.Execute
        QdfPunteggi.Close

        Set QdfPunteggi = db.QueryDefs("QryCalcolaPunteggio2_2")
        QdfPunteggi.Parameters("GaraImp") = Id
        QdfPunteggi.Parameters("PiazzamentoImp") = DMax("Graduatoria", "Punteggi", "IdLocalità = " & Forms!ImpostaLocalitàMeeting!CercaLocalità) + 1
        QdfPunteggi.Parameters("PunteggioImp") = Forms!LocalitàDati!PunteggioMinimoGare2
        QdfPunteggi.Execute
        QdfPunteggi.Close

        Set QdfPariMerito = db.QueryDefs("QryPariMerito")
        QdfPariMerito.Parameters("GaraImp") = Id
        QdfPariMerito.Parameters("PiazzamentoImp") = GraduatoriaMax
        QdfPariMerito.Parameters("[forms]![Parametri]![Regione]") = Forms!Parametri!Regione
        Set RcsPariMerito = QdfPariMerito.OpenRecordset()
        Do Until RcsPariMerito.EOF
            PunteggioTemp = 0
            For i = 1 To RcsPariMerito!PariMerito
                Select Case RcsPariMerito!TipoAtleta
                    Case "A"
                        If RcsPariMerito!Piazzamento + i - 1 <= GraduatoriaMax Then
                            PunteggioTemp = PunteggioTemp + DLookup("Punteggio2", "Punteggi", "IdLocalità = " & Forms!ImpostaLocalitàMeeting!CercaLocalità & " and Graduatoria = " & RcsPariMerito!Piazzamento + i - 1)
                        Else
                            PunteggioTemp = PunteggioTemp + Forms!LocalitàDati!PunteggioMinimoGare2
                        End If
                    Case "M"
                        If RcsPariMerito!Piazzamento + i - 1 <= GraduatoriaMax Then
                            PunteggioTemp = PunteggioTemp + DLookup("Punteggio", "Punteggi", "IdLocalità = " & Forms!ImpostaLocalitàMeeting!CercaLocalità & " and Graduatoria = " & RcsPariMerito!Piazzamento + i - 1)
                        Else
                            PunteggioTemp = PunteggioTemp + Forms!LocalitàDati!PunteggioMinimoGare
                        End If
                End Select
            Next i
            Set QdfAggPuntiPariMerito = db.QueryDefs("QCmdAggPuntiPariMerito")
            QdfAggPuntiPariMerito.Parameters("CategoriaImp") = RcsPariMerito!Categoria
            QdfAggPuntiPariMerito.Parameters("SessoImp") = RcsPariMerito!Sesso
            QdfAggPuntiPariMerito.Parameters("GaraImp") = Id
            QdfAggPuntiPariMerito.Parameters("PiazzamentoImp") = RcsPariMerito!Piazzamento
            QdfAggPuntiPariMerito.Parameters("PunteggioImp") = Format(PunteggioTemp / RcsPariMerito!PariMerito, "#.00")
            QdfAggPuntiPariMerito.Execute
            QdfAggPuntiPariMerito.Close

            RcsPariMerito.MoveNext
        Loop
        Set qdefCalcolaPunteggioJolly = db.QueryDefs("QryCalcolaPunteggioJolly")
        qdefCalcolaPunteggioJolly.Parameters("GaraImp") = Id
        qdefCalcolaPunteggioJolly.Execute
        qdefCalcolaPunteggioJolly.Close
    End If
    Dim QAggFlagStampato As Object
    Set QAggFlagStampato = db.QueryDefs("QAggFlagStampato")
    QAggFlagStampato.Parameters("GaraImp") = GaraNum
    QAggFlagStampato.Execute
    QAggFlagStampato.Close
    If Forms!LocalitàDati!FlagClassificaRegione Then
        Call PiazzamentoSoloRegione(GaraNum, Id)
    End If
    DoCmd.SetWarnings True
    DoCmd.Echo True
End Function
Function ClassificaAssoluta(ByRef Id As Long)
    Dim db As Object
    Dim RisultatiQ As Object
    Dim Risultati As Object
    Dim QdfPunteggi As Object
    Dim Temp As Single
    Dim i As Integer
    Dim x As Integer
    Dim Ristampa As Boolean
    Dim DocName As String
    Dim risposta As Integer
    Dim Sesso As String
    Dim SessoTemp As String
    Dim Messaggio As String


    DocName = "ReportRisultati"
    Set db = CurrentDb()
    DoCmd.SetWarnings False

    Set RisultatiQ = db.QueryDefs("QryRisultatiClAssoluta")
    RisultatiQ.Parameters("GaraImp") = Id
    'Set Risultati = CurrentDb.OpenRecordset("QryRisultatiClAssoluta")
    Set Risultati = RisultatiQ.OpenRecordset()
    Do Until Risultati.EOF
        SessoTemp = Risultati!Sesso
        i = 1
        Temp = 0
        Do While Risultati!Sesso = SessoTemp
            If Risultati!TempoGara > Temp Then
                x = i
                Risultati.Edit
                Risultati!PiazzAss = x
                Risultati.Update
                Temp = Risultati!TempoGara
            Else
                Risultati.Edit
                Risultati!PiazzAss = x
                Risultati.Update
            End If
            i = i + 1
            Risultati.MoveNext
            If Risultati.EOF Then
                Exit Do
            End If
        Loop
    Loop
    RisultatiQ.Close
    Risultati.Close

    DoCmd.Echo True
End Function
Function ClassificaAssolutaPunti(ByRef Id As Long)
    Dim db As Object
    Dim RisultatiQ As Object
    Dim Risultati As Object
    Dim QdfPunteggi As Object
    Dim Temp As Single
    Dim i As Integer
    Dim x As Integer
    Dim Ristampa As Boolean
    Dim DocName As String
    Dim risposta As Integer
    Dim Sesso As String
    Dim SessoTemp As String
    Dim Messaggio As String

    If DCount("CodiceAtleta", "QryRisultati", "IdGaraLocalità = " & Id & " and Esitogara <> 2") = 0 Then
        Beep
        Messaggio = "Nessun Risultato valido da stampare: inserire almeno un risultato ed il relativo tempo gara"
        MsgBox Messaggio
        Exit Function
    End If

    DoCmd.SetWarnings False
    DoCmd.Echo False
    DocName = "ReportRisultati"
    Set db = CurrentDb()

    DoCmd.SetWarnings False

    Set RisultatiQ = db.QueryDefs("QryRisultatiClAssolutaPunti")
    RisultatiQ.Parameters("GaraImp") = Id
    Set Risultati = RisultatiQ.OpenRecordset()
    Do Until Risultati.EOF
        SessoTemp = Risultati!Sesso
        i = 1
        Temp = 10000
        Do While Risultati!Sesso = SessoTemp
            If Risultati!PuntiTab < Temp Then
                x = i
                Risultati.Edit
                Risultati!PiazzAss = x
                Risultati.Update
                Temp = Risultati!PuntiTab
            Else
                Risultati.Edit
                Risultati!PiazzAss = x
                Risultati.Update
            End If
            i = i + 1
            Risultati.MoveNext
            If Risultati.EOF Then
                Exit Do
            End If
        Loop
    Loop
    RisultatiQ.Close
    Risultati.Close

    DoCmd.Echo True
End Function
Function OrdineArrivo(ByRef Id As Long)
    Dim RisultatiQ As Object
    Dim Risultati As Object
    Dim QdfPunteggi As Object
    Dim Temp As Single
    Dim i As Integer
    Dim x As Integer
    Dim Ristampa As Boolean
    Dim DocName As String
    Dim risposta As Integer
    Dim Sesso As String
    Dim Messaggio As String

    If DCount("CodiceAtleta", "QryRisultati", "Id = " & Id & " and Esitogara <> 2") = 0 Then
        Beep
        Messaggio = "Nessun Risultato valido da stampare: inserire almeno un risultato ed il relativo tempo gara"
        MsgBox Messaggio
        Exit Function
    End If

    DoCmd.SetWarnings False
    DoCmd.Echo False

    DoCmd.SetWarnings False

    Set RisultatiQ = CurrentDb.QueryDefs("QryOrdineArrivo")
    RisultatiQ.Parameters("GaraImp") = Id
    Set Risultati = RisultatiQ.OpenRecordset()
    i = 1
    Temp = 0
    Do Until Risultati.EOF
        If Risultati!TempoGara > Temp Then
            x = i
            Risultati.Edit
            Risultati!OrdineArrivo = x
            Risultati.Update
            Temp = Risultati!TempoGara
        Else
            Risultati.Edit
            Risultati!OrdineArrivo = x
            Risultati.Update
        End If
        i = i + 1
        Risultati.MoveNext
    Loop
    RisultatiQ.Close
    Risultati.Close

    DoCmd.Echo True
End Function

Function iscrizioni()
    Dim db As Object
    Dim rcsIscrizioni As Object
    Dim FineDistanza As Integer
    Set db = CurrentDb()
    Set rcsIscrizioni = db.OpenRecordset("Iscrizioni")
    Do Until rcsIscrizioni.EOF
        If Not IsNull(rcsIscrizioni!Gara) Then
            FineDistanza = InStr(1, rcsIscrizioni!Gara, " ", 1) - 1
            If FineDistanza > 0 Then
                rcsIscrizioni.Edit
                rcsIscrizioni!Gara = mID(rcsIscrizioni!Gara, 1, FineDistanza) & mID(rcsIscrizioni!Gara, FineDistanza + 2, 2)
                rcsIscrizioni.Update
            End If
        End If
        rcsIscrizioni.MoveNext
    Loop
End Function
Function TempoIscrizione()
    Dim db As Object
    Dim rcsIscrizioni As Object
    Dim FineMinuti As Integer
    Dim FineSecondi As Integer
    Dim Minuti As Integer
    Dim secondi As Integer
    Dim Centesimi As Integer
    Dim TempoTxt As String
    Dim lunghezza As Integer
    Dim InizioSecondi As Integer
    Set db = CurrentDb()
    Set rcsIscrizioni = db.OpenRecordset("Iscrizioni")
    Do Until rcsIscrizioni.EOF
        If Not IsNull(rcsIscrizioni!TempoIscrizione) Then
            lunghezza = Len(rcsIscrizioni!TempoIscrizione)
            FineMinuti = InStr(1, rcsIscrizioni!TempoIscrizione, "'", 1) - 1
            If FineMinuti > 0 Then
                Minuti = mID(rcsIscrizioni!TempoIscrizione, 1, FineMinuti)
            Else
                Minuti = 0
            End If
            FineSecondi = InStr(1, rcsIscrizioni!TempoIscrizione, """", 1) - 1
            If FineSecondi > 0 Then
                InizioSecondi = lunghezza - FineSecondi + 2
                secondi = mID(rcsIscrizioni!TempoIscrizione, InizioSecondi - 2, 2)
            Else
                secondi = 0
            End If
            Centesimi = Right(rcsIscrizioni!TempoIscrizione, 2)
            TempoTxt = Format(Minuti, "00") & "." & Format(secondi, "00") & "." & Format(Centesimi, "00")
        Else
            Minuti = 0
            secondi = 0
            Centesimi = 0
            TempoTxt = "00.00.00"
        End If
        rcsIscrizioni.Edit
        rcsIscrizioni!TempoTxt = TempoTxt
        rcsIscrizioni!Min = Minuti
        rcsIscrizioni!Sec = secondi
        rcsIscrizioni!Cent = Centesimi
        rcsIscrizioni.Update
        rcsIscrizioni.MoveNext
    Loop
End Function
Function StampaModuloCartellino()
    Dim Scheda1 As Form
    On Error Resume Next
    Set Scheda1 = Screen.ActiveForm
    If Err = 0 Then
        Scheda1.Visible = False
    End If
    DoCmd.OpenReport "Cartellino", acViewPreview
End Function
Function StampaModuloStaffetta()
    Dim Scheda1 As Form
    On Error Resume Next
    Set Scheda1 = Screen.ActiveForm
    If Err = 0 Then
        Scheda1.Visible = False
    End If
    DoCmd.OpenReport "CartellinoStaff", acViewPreview
End Function
Function StampaCartellini()
    On Error Resume Next
    Dim Scheda1 As Form
    Set Scheda1 = Screen.ActiveForm
    If Err > 0 Then
        DoCmd.OpenForm "StampaCartellini"
    Else
        DoCmd.OpenForm "StampaCartellini", , , , , , Scheda1.Name
        Scheda1.Visible = False
    End If
End Function
Function GestioneMeeting()
    Forms!inizio!SceltaApplicazione = 1
    On Error Resume Next
    Dim Scheda1 As Form
    Set Scheda1 = Screen.ActiveForm
    If Err > 0 Then
        DoCmd.OpenForm "ImpostaLocalitàMeeting"
    Else
        DoCmd.OpenForm "ImpostaLocalitàMeeting", , , , , , Scheda1.Name
        Scheda1.Visible = False
    End If
End Function
Function ClassificaSocietàParziale(Optional Punteggio As Integer = 1)
    Dim risposta As String
    TipoStampa = 1
    risposta = ClassificaSocietà(1000, , , Punteggio)
End Function
Function ClassificaSocietàTotale(Optional Punteggio As Integer = 1)
    Dim risposta As String
    TipoStampa = 3
    risposta = ClassificaSocietà(1000, , , Punteggio)
End Function
Function ClassificaSocietà(Turno, Optional SenzaStaffette As Boolean, Optional TipoClassificaSocieta As String = "", Optional Punteggio As Integer = 1)
On Error GoTo err_ClassificaSocietà
    Const sqlAccodaClassifica As String = "INSERT INTO ClassificaSocietà ( CodSocietà, IdLocalità, Punteggio, IdFascia ) " & _
                                           "SELECT ClassificaSocietaTemp.CodSocietà, ClassificaSocietaTemp.IdLocalità, Sum(ClassificaSocietaTemp.Punteggio) AS Punti, ClassificaSocietaTemp.IdFascia " & _
                                           "FROM ClassificaSocietaTemp " & _
                                           "GROUP BY ClassificaSocietaTemp.CodSocietà, ClassificaSocietaTemp.IdLocalità, ClassificaSocietaTemp.IdFascia"

    Dim Messaggio As String
    Dim numStaffette As Integer

    DoCmd.SetWarnings False
    If DCount("CodiceAtleta", "QryRisultati", "EsitoGara=1") = 0 Then
        Beep
        Messaggio = "Nessun Risultato gara ancora inserito"
        MsgBox Messaggio
        Exit Function
    End If
    CurrentDb.Execute "DELETE * FROM ClassificaSocietà WHERE ClassificaSocietà.IdLocalità = " & [Forms]![ImpostaLocalitàMeeting]![CercaLocalità]

    If Forms!inizio!Comitato = "Uisp" Then 'And Forms!LocalitàDati!TipoCampionato = 1 Then
        Forms!inizio!Parametro1 = Forms!LocalitàDati!DataManifestazione
        Call AggFasceUisp
    ElseIf Forms!inizio!Comitato = "Fin" And Forms!LocalitàDati!PunteggioFasce = -1 Then
        Call AggFasceFIN
    End If
    numStaffette = Nz(Forms!LocalitàDati!NumStaffetteDuplicateValide, 1)
    Call AzzeraPunteggiStaffette_Duplicate(numStaffette) 'punteggio solo ad num staffette per società/sesso/categoria definite in impostazioni località
    'aggiorno flag validità punteggio per classifica societa in base al limite delle gare per atleta
    Call AggFlagPuntiValidiClSocietà
    Call AggFlagPuntiValidiClSocietàPerformance
    'If Forms!LocalitàDati!LimiteGareClMSocieta > 100 Then
    Call classificaSocietaSenzaFiltroGare(Turno, SenzaStaffette, TipoClassificaSocieta, Punteggio)
'--------------------
    ' nel caso ci sia necessità di ripristinare questa parte di codice è necessario testare il limite di staffette
    'inserire un alert: se il numero di staffette è superiore a 100 chiedere se proseguire. Se la risposta è positiva il numero di staffette viene limitato uguale alle gare maschili altrimenti esco dalla funzione
'---------------------------

    'ElseIf Forms!LocalitàDati!LimiteGareClFSocieta = 0 Then
        'CurrentDb.Execute ("delete * from ClassificaSocietaTemp")
        'Call classificaSocietaConFiltroGare(Turno, 1, Forms!LocalitàDati!LimiteGareClMSocieta, 0)
        'If Forms!LocalitàDati!LimiteStaffetteClFSocieta = 0 Then
            'Call classificaSocietaConFiltroGareStaffette(Turno, 1, Forms!LocalitàDati!LimiteStaffetteClMSocieta, 0)
        'Else
            'Call classificaSocietaConFiltroGareStaffette(Turno, 0, Forms!LocalitàDati!LimiteStaffetteClMSocieta, Forms!LocalitàDati!LimiteStaffetteClFSocieta)
        'End If
        'CurrentDb.Execute sqlAccodaClassifica
        'Call agg_Medaglie_Media_ClSocConFiltro(Turno)
    'Else
        'CurrentDb.Execute ("delete * from ClassificaSocietaTemp")
        'Call classificaSocietaConFiltroGare(Turno, 0, Forms!LocalitàDati!LimiteGareClMSocieta, Forms!LocalitàDati!LimiteGareClFSocieta)
        'If Forms!LocalitàDati!LimiteStaffetteClFSocieta = 0 Then
            'Call classificaSocietaConFiltroGareStaffette(Turno, 1, Forms!LocalitàDati!LimiteStaffetteClMSocieta, 0)
        'Else
            'Call classificaSocietaConFiltroGareStaffette(Turno, 0, Forms!LocalitàDati!LimiteStaffetteClMSocieta, Forms!LocalitàDati!LimiteStaffetteClFSocieta)
        'End If
        'CurrentDb.Execute sqlAccodaClassifica
        'Call agg_Medaglie_Media_ClSocConFiltro(Turno)
    'End If
    If Punteggio = 1 Then
        If Forms!LocalitàDati!TipoPunteggio = 1 Then
            Forms!inizio!TipoPunteggio = Forms!LocalitàDati!DescClassificaPuntiTabellari
        Else
            Forms!inizio!TipoPunteggio = Forms!LocalitàDati!DescClassificaPunti
        End If
    Else
        Forms!inizio!TipoPunteggio = Forms!LocalitàDati!DescClassificaPunti2
    End If
    'inserire aggiornamento #punteggio con classifica società importata per gli agonisti o master
    CurrentDb.Execute "delete * from PuntiBaseSocietà"
    If Punteggio = 2 Then
        DoCmd.OpenQuery "cmdAccodaPuntiBaseAgonisti"
    ElseIf Punteggio = 1 Then
        DoCmd.OpenQuery "cmdAccodaPuntiBaseMaster"
    End If
    DoCmd.OpenQuery "cmdAggPuntiBaseClassificaSocietà"
    DoCmd.OpenQuery "cmdAccodaPuntiBaseInClassificaSocietà"
    'inserire aggiornamento #punteggio staffette virtuali
    If Forms!LocalitàDati!StaffettaVirtuale Then
        Call ClassificaStaffettaVirtuale 'elaboro le classifiche delle staffette virtuali e creo totale punteggio per società
        If Punteggio = 2 Then
            DoCmd.OpenQuery "cmdAggPuntiSocietaConStaffettaVirtuale" 'aggiorna punteggi con staffetta virtuale agonisti
        End If
    End If

    Call OrdinamentoClassificaSocieta(Punteggio)
    Call ReportClassificaSocieta(TipoClassificaSocieta, Punteggio)
exit_ClassificaSocietà:
    On Error Resume Next
    'CurrentDb.Execute ("delete * from ClassificaSocietaTemp")
    Exit Function
err_ClassificaSocietà:
    GestisciErrore "ClassificaSocietà"   ' revisione: messaggio + registro + ripristino avvisi (era: MsgBox Err.Description)
    Resume exit_ClassificaSocietà
End Function
Function ClassificaSocietànew(Turno, Optional SenzaStaffette As Boolean, Optional TipoClassificaSocieta As String = "", Optional Punteggio As Integer = 1)
On Error GoTo err_ClassificaSocietà
    Const sqlAccodaClassifica As String = "INSERT INTO ClassificaSocietà ( CodSocietà, IdLocalità, Punteggio, IdFascia ) " & _
                                           "SELECT ClassificaSocietaTemp.CodSocietà, ClassificaSocietaTemp.IdLocalità, Sum(ClassificaSocietaTemp.Punteggio) AS Punti, ClassificaSocietaTemp.IdFascia " & _
                                           "FROM ClassificaSocietaTemp " & _
                                           "GROUP BY ClassificaSocietaTemp.CodSocietà, ClassificaSocietaTemp.IdLocalità, ClassificaSocietaTemp.IdFascia"

    Dim Messaggio As String
    Dim numStaffette As Integer

    DoCmd.SetWarnings False
    If DCount("CodiceAtleta", "QryRisultati", "EsitoGara=1") = 0 Then
        Beep
        Messaggio = "Nessun Risultato gara ancora inserito"
        MsgBox Messaggio
        Exit Function
    End If
    CurrentDb.Execute "DELETE * FROM ClassificaSocietà WHERE ClassificaSocietà.IdLocalità = " & [Forms]![ImpostaLocalitàMeeting]![CercaLocalità]

    If Forms!inizio!Comitato = "Uisp" And Forms!LocalitàDati!TipoCampionato = 1 Then
        Forms!inizio!Parametro1 = Forms!LocalitàDati!DataManifestazione
        Call AggFasceUisp
    ElseIf Forms!inizio!Comitato = "Fin" And Forms!LocalitàDati!PunteggioFasce = -1 Then
        Call AggFasceFIN
    End If
    numStaffette = Nz(Forms!LocalitàDati!NumStaffetteDuplicateValide, 1)
    Call AzzeraPunteggiStaffette_Duplicate(numStaffette) 'punteggio solo ad num staffette per società/sesso/categoria definite in impostazioni località
    'aggiorno flag validità punteggio per classifica societa in base al limite delle gare per atleta
    Call AggFlagPuntiValidiClSocietà
    Call AggFlagPuntiValidiClSocietàPerformance
    If Forms!LocalitàDati!LimiteGareClMSocieta > 100 Then
        Call classificaSocietaSenzaFiltroGare(Turno, SenzaStaffette, TipoClassificaSocieta, Punteggio)
    ElseIf Forms!LocalitàDati!LimiteGareClFSocieta = 0 Then
        CurrentDb.Execute ("delete * from ClassificaSocietaTemp")
        Call classificaSocietaConFiltroGare(Turno, 1, Forms!LocalitàDati!LimiteGareClMSocieta, 0)
        If Forms!LocalitàDati!LimiteStaffetteClFSocieta = 0 Then
            Call classificaSocietaConFiltroGareStaffette(Turno, 1, Forms!LocalitàDati!LimiteStaffetteClMSocieta, 0)
        Else
            Call classificaSocietaConFiltroGareStaffette(Turno, 0, Forms!LocalitàDati!LimiteStaffetteClMSocieta, Forms!LocalitàDati!LimiteStaffetteClFSocieta)
        End If
        CurrentDb.Execute sqlAccodaClassifica
        Call agg_Medaglie_Media_ClSocConFiltro(Turno)
    Else
        CurrentDb.Execute ("delete * from ClassificaSocietaTemp")
        Call classificaSocietaConFiltroGare(Turno, 0, Forms!LocalitàDati!LimiteGareClMSocieta, Forms!LocalitàDati!LimiteGareClFSocieta)
        If Forms!LocalitàDati!LimiteStaffetteClFSocieta = 0 Then
            Call classificaSocietaConFiltroGareStaffette(Turno, 1, Forms!LocalitàDati!LimiteStaffetteClMSocieta, 0)
        Else
            Call classificaSocietaConFiltroGareStaffette(Turno, 0, Forms!LocalitàDati!LimiteStaffetteClMSocieta, Forms!LocalitàDati!LimiteStaffetteClFSocieta)
        End If
        CurrentDb.Execute sqlAccodaClassifica
        Call agg_Medaglie_Media_ClSocConFiltro(Turno)
    End If
    If Punteggio = 1 Then
        If Forms!LocalitàDati!TipoPunteggio = 1 Then
            Forms!inizio!TipoPunteggio = Forms!LocalitàDati!DescClassificaPuntiTabellari
        Else
            Forms!inizio!TipoPunteggio = Forms!LocalitàDati!DescClassificaPunti
        End If
    Else
        Forms!inizio!TipoPunteggio = Forms!LocalitàDati!DescClassificaPunti2
    End If
    'inserire aggiornamento #punteggio con classifica società importata per gli agonisti o master
    CurrentDb.Execute "delete * from PuntiBaseSocietà"
    If Punteggio = 2 Then
        DoCmd.OpenQuery "cmdAccodaPuntiBaseAgonisti"
    ElseIf Punteggio = 1 Then
        DoCmd.OpenQuery "cmdAccodaPuntiBaseMaster"
    End If
    DoCmd.OpenQuery "cmdAggPuntiBaseClassificaSocietà"
    DoCmd.OpenQuery "cmdAccodaPuntiBaseInClassificaSocietà"
    'inserire aggiornamento #punteggio staffette virtuali
    If Forms!LocalitàDati!StaffettaVirtuale Then
        Call ClassificaStaffettaVirtuale 'elaboro le classifiche delle staffette virtuali e creo totale punteggio per società
        If Punteggio = 2 Then
            DoCmd.OpenQuery "cmdAggPuntiSocietaConStaffettaVirtuale" 'aggiorna punteggi con staffetta virtuale agonisti
        End If
    End If

    Call OrdinamentoClassificaSocieta(Punteggio)
    Call ReportClassificaSocieta(TipoClassificaSocieta, Punteggio)
exit_ClassificaSocietà:
    On Error Resume Next
    'CurrentDb.Execute ("delete * from ClassificaSocietaTemp")
    Exit Function
err_ClassificaSocietà:
    GestisciErrore "ClassificaSocietànew"   ' revisione: messaggio + registro + ripristino avvisi (era: MsgBox Err.Description)
    Resume exit_ClassificaSocietà
End Function
Sub OrdinamentoClassificaSocieta(Optional Punteggio = 1)
On Error GoTo err_OrdinamentoClassificaSocieta
    Dim fascia As Variant
    Dim fasciaPrecedente As Variant
    Dim Posizione As Long
    Dim qdfClassifica As Object
    Dim rcsClassifica As Object

    Set qdfClassifica = CurrentDb.QueryDefs("QryClassificaSocietà2")
    qdfClassifica.Parameters("[Forms]![ImpostaLocalitàMeeting]![CercaLocalità]") = [Forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    qdfClassifica.Parameters("[Forms]![LocalitàDati]![EscludiOrgSocieta]") = [Forms]![LocalitàDati]![EscludiOrgSocieta]
    qdfClassifica.Parameters("[Forms]![LocalitàDati]![Organizzazione]") = [Forms]![LocalitàDati]![Organizzazione]
    Set rcsClassifica = qdfClassifica.OpenRecordset()
    Do Until rcsClassifica.EOF
        fascia = Nz(rcsClassifica!IdFascia, 0)
        If IsEmpty(fasciaPrecedente) Or fascia <> fasciaPrecedente Then
            Posizione = 0
            fasciaPrecedente = fascia
        End If
        Posizione = Posizione + 1
        rcsClassifica.Edit
        rcsClassifica!Piazzamento = Posizione
        rcsClassifica.Update
        rcsClassifica.MoveNext
    Loop
exit_OrdinamentoClassificaSocieta:
    On Error Resume Next
    Set qdfClassifica = Nothing
    Set rcsClassifica = Nothing
    Exit Sub
err_OrdinamentoClassificaSocieta:
    GestisciErrore "OrdinamentoClassificaSocieta"   ' revisione: messaggio + registro + ripristino avvisi (era: MsgBox Err.Description)
    Resume exit_OrdinamentoClassificaSocieta
End Sub
Sub OrdinamentoClassificaSocietaStagione()
On Error GoTo err_OrdinamentoClassificaSocietaStagione
    Dim qdfClassifica As Object
    Dim rcsClassifica As Object
    Dim i As Integer
    Dim Temp As Double

    Set qdfClassifica = CurrentDb.QueryDefs("QryClassificaSocietà2Stagione")
    Set rcsClassifica = qdfClassifica.OpenRecordset()
    Do Until rcsClassifica.EOF
        i = i + 1
        Temp = rcsClassifica!Punteggio
        rcsClassifica.Edit
        rcsClassifica!Piazzamento = i
        rcsClassifica.Update
        rcsClassifica.MoveNext
        If rcsClassifica.EOF Then
            Exit Do
        End If
    Loop
exit_OrdinamentoClassificaSocietaStagione:
    On Error Resume Next
    Set qdfClassifica = Nothing
    Set rcsClassifica = Nothing
    Exit Sub
err_OrdinamentoClassificaSocietaStagione:
    GestisciErrore "OrdinamentoClassificaSocietaStagione"   ' revisione: messaggio + registro + ripristino avvisi (era: MsgBox Err.Description)
    Resume exit_OrdinamentoClassificaSocietaStagione
End Sub
Function ClassificaSocietàTurno(Optional Punteggio As Integer = 1)
    Dim risposta As String
    Dim TurnoRif
    TurnoRif = CInt(InputBox("INSERIRE IL TURNO DI RIFERIMENTO" & vbCrLf & "per la stampa della classifica SOCIETA'", "Turno di riferimento", 1000))
    If TurnoRif <> "" Then
        If VarType(TurnoRif) = vbInteger And TurnoRif <= DMax("Turno", "LocalitàTurni", "IdLocalità = " & Forms!ImpostaLocalitàMeeting!CercaLocalità) Then
            TipoStampa = 2
            Forms!ImpostaLocalitàMeeting!TurnoClSocietà = TurnoRif
            risposta = ClassificaSocietà(TurnoRif, , , Punteggio)
        Else
            MsgBox "Turno inserito non valido", vbExclamation + vbOKOnly, "Input non valido"
        End If
    End If
End Function
Function Caricata(NomeScheda)
' Accetta:     un nome di scheda
' Esegue:      determina se la scheda è caricata
' Restituisce: True se la scheda specificata è caricata,
'              False se la scheda specificata non è caricata
' Da:          Manuale dell'utente, Capitolo 25

    Dim i

    Caricata = False
    For i = 0 To Forms.Count - 1
        If Forms(i).FormName = NomeScheda Then
            Caricata = True
            Exit Function       ' Termina il ciclo dopo aver trovato la scheda.
        End If
    Next

End Function
Function ChiudiReport()
    DoCmd.Close
    Forms!inizio.Visible = True
End Function
Sub InizialiMaiuscole()
    Dim Controllo As Control
    Dim lunghezza As Integer
    Dim valore As String
    Dim ValoreFinale As String
    Dim i As Integer
    Set Controllo = Screen.ActiveControl
    If Not IsNull(Controllo) Then
        lunghezza = Len(Controllo)
        valore = UCase(mID$(Controllo, 1, 1))
        ValoreFinale = ValoreFinale & valore
        For i = 2 To lunghezza
            valore = mID$(Controllo, i, 1)

            If valore = Chr$(39) Or valore = Chr$(146) Or valore = Chr$(46) Then 'Apostrofo o punto
                ValoreFinale = ValoreFinale & valore
                i = i + 1
                valore = UCase(mID$(Controllo, i, 1))
                ValoreFinale = ValoreFinale & valore
                i = i + 1
                valore = mID$(Controllo, i, 1)
            End If

            If valore = Chr$(94) Then
                i = i + 1
                valore = mID$(Controllo, i, 1)
                Do Until valore = Chr$(94)
                    ValoreFinale = ValoreFinale & valore
                    i = i + 1
                    valore = mID$(Controllo, i, 1)
                Loop
                i = i + 1
                valore = mID$(Controllo, i, 1)
            End If

            If valore = Chr$(146) Or valore = Chr$(46) Then
                ValoreFinale = ValoreFinale & valore
                i = i + 1
                valore = UCase(mID$(Controllo, i, 1))
                ValoreFinale = ValoreFinale & valore
                i = i + 1
                valore = mID$(Controllo, i, 1)
            End If

            If valore <> Chr$(32) Then
                valore = LCase(mID$(Controllo, i, 1))
                ValoreFinale = ValoreFinale & valore
            Else
                ValoreFinale = ValoreFinale & valore
                Do While valore = Chr$(32)
                    i = i + 1
                    valore = UCase(mID$(Controllo, i, 1))
                Loop
                If valore = Chr$(94) Then
                    i = i + 1
                    valore = mID$(Controllo, i, 1)
                    Do Until valore = Chr$(94)
                        ValoreFinale = ValoreFinale & valore
                        i = i + 1
                        valore = mID$(Controllo, i, 1)
                    Loop
                    i = i + 1
                    valore = mID$(Controllo, i, 1)
                End If
                ValoreFinale = ValoreFinale & valore
            End If
            If valore = Chr$(40) Then
                Do Until valore = Chr$(41)
                    i = i + 1
                    valore = UCase(mID$(Controllo, i, 1))
                    Do While valore = Chr$(32)
                        i = i + 1
                        valore = UCase(mID$(Controllo, i, 1))
                    Loop
                    ValoreFinale = ValoreFinale & valore
                Loop
            End If
        Next i
        Controllo = ValoreFinale
    End If
End Sub
Function StampaMeetingProgrammaGare()
    Forms!inizio!SceltaApplicazione = 1
    On Error Resume Next
    Dim Scheda1 As Form
    Set Scheda1 = Screen.ActiveForm
    If Err > 0 Then
        DoCmd.OpenForm "ProgrammaGareMeeting"
    Else
        DoCmd.OpenForm "ProgrammaGareMeeting", , , , , , Scheda1.Name
        Scheda1.Visible = False
    End If
End Function
Function StampaMeetingStatisticaGare()
    Dim Scheda1 As Form
    Set Scheda1 = Screen.ActiveForm
    Scheda1.Visible = False
    DoCmd.OpenReport "MeetingStatisticaGare", A_PREVIEW
End Function
Function StampaMeetingRiepilogoStatistico()
    Dim Scheda1 As Form
    Set Scheda1 = Screen.ActiveForm
    Scheda1.Visible = False
    DoCmd.OpenReport "MeetingRiepilogoStatistico", A_PREVIEW
End Function
Sub StampaModuliMeeting()
    Dim db As Object
    Dim Società As Object
    Dim QIscrizioniMeeting As Object

    Set db = CurrentDb
    Set Società = db.OpenRecordset("MeetingSocietà")
    Set QIscrizioniMeeting = db.QueryDefs("ModuliIscrizioniMeeting")
    DoCmd.SetWarnings False

    Do Until Società.EOF
        Forms!ModuliIscrizione!Denominazione = Società!Denominazione
        DoCmd.RepaintObject A_FORM, "ModuliIscrizione"
        DoCmd.OpenReport "ModuliIscrizioniMeeting", A_NORMAL
        Società.MoveNext
    Loop
    DoCmd.SetWarnings True
End Sub
Function StampaModuloIscrizioni()
    On Error Resume Next
    Dim Scheda1 As Form
    Set Scheda1 = Screen.ActiveForm
    If Err > 0 Then
        DoCmd.OpenForm "ModuloIscrizioniGare"
    Else
        DoCmd.OpenForm "ModuloIscrizioniGare", , , , , , Scheda1.Name
        Scheda1.Visible = False
    End If
End Function
Function StampaResoContoMeeting()
    On Error Resume Next
    Dim Scheda1 As Form
    Set Scheda1 = Screen.ActiveForm
    If Err > 0 Then
        DoCmd.OpenForm "StampaResoConto"
    Else
        DoCmd.OpenForm "StampaResoConto", , , , , , Scheda1.Name
        Scheda1.Visible = False
    End If
End Function
Function StampaSocietàMeeting()
    Dim Scheda1 As Form
    Set Scheda1 = Screen.ActiveForm
    Scheda1.Visible = False
    DoCmd.OpenReport "MeetingElencoSocietà", A_PREVIEW
End Function
Function StampaStatistica()
    Dim Scheda1 As Form
    Set Scheda1 = Screen.ActiveForm
    Scheda1.Visible = False
    DoCmd.OpenReport "Statistica", A_PREVIEW
End Function
Function VIsStaffette()
    If DCount("IdGara", "QGareLocalità2Staffette", "Staffetta = -1") > 0 Then
        Dim risposta As Integer
        risposta = ApriForm("StaffetteIscrizioni")
    Else
        MsgBox "ATTENZIONE!!!" & vbCrLf & "NESSUNA STAFFETTA INSERITA NEL PROGRAMMA GARE", vbCritical, "GARE NON PRESENTI"
    End If
End Function
Function DatiLocalità()
    On Error Resume Next
    Dim Scheda1 As Form
    Set Scheda1 = Screen.ActiveForm
    If Err > 0 Then
        DoCmd.OpenForm "Località"
    Else
        DoCmd.OpenForm "Località", , , , , , Scheda1.Name
        Scheda1.Visible = False
    End If
End Function
Function VisualizzaImpostaLocalitàMeeting()
    On Error Resume Next
    Dim Scheda1 As Form
    Set Scheda1 = Screen.ActiveForm
    If Err > 0 Then
        DoCmd.OpenForm "ImpostaLocalitàMeeting"
    Else
        DoCmd.OpenForm "ImpostaLocalitàMeeting", , , , , , Scheda1.Name
        Scheda1.Visible = False
    End If
End Function

Function VisualizzaMeetingAtleti()
    On Error Resume Next
    Dim Scheda1 As Form
    Set Scheda1 = Screen.ActiveForm
    If Err > 0 Then
        DoCmd.OpenForm "MeetingAtleti"
    Else
        DoCmd.OpenForm "MeetingAtleti", , , , , , Scheda1.Name
        Scheda1.Visible = False
    End If
End Function
Function VisualizzaIscrizioniMeeting()
    On Error Resume Next
    Dim Scheda1 As Form
    Set Scheda1 = Screen.ActiveForm
    If Err > 0 Then
        DoCmd.OpenForm "MeetingIscrizioni"
    Else
        DoCmd.OpenForm "MeetingIscrizioni", , , , , , Scheda1.Name
        Scheda1.Visible = False
    End If
End Function
Function VisualizzaModuliIscrizione()
    On Error Resume Next
    Dim Scheda1 As Form
    Set Scheda1 = Screen.ActiveForm
    If Err > 0 Then
        DoCmd.OpenForm "ModuliIscrizione"
    Else
        DoCmd.OpenForm "ModuliIscrizione", , , , , , Scheda1.Name
        Scheda1.Visible = False
    End If
End Function
Function VisualizzaRipristinoLocalitàMeeting()
    Dim Scheda1 As Form
    Set Scheda1 = Screen.ActiveForm
    Scheda1.Visible = False
    DoCmd.OpenForm "RipristinoLocalitàMeeting"
End Function
Function RisultatiMeetingConRegistrazione()
    Dim Messaggio As String
    Dim risposta As Integer
    If DCount("CodiceAtleta", "QryMeetingGareIscrizioni") > 0 Then
        On Error Resume Next
        Dim Scheda1 As Form
        Set Scheda1 = Screen.ActiveForm
        If Err > 0 Then
            DoCmd.OpenForm "RisultatiConRegistrazione"
        Else
            DoCmd.OpenForm "RisultatiConRegistrazione", , , , , , Scheda1.Name
            Scheda1.Visible = False
        End If
    Else
        Beep
        Messaggio = "Attenzione non è presente nessuna iscrizione"
        MsgBox Messaggio
    End If
End Function
Function VisualizzaStampaCartellini()
    On Error Resume Next
    Dim Scheda1 As Form
    Set Scheda1 = Screen.ActiveForm
    If Err > 0 Then
        DoCmd.OpenForm "StampaCartellini"
    Else
        DoCmd.OpenForm "StampaCartellini", , , , , , Scheda1.Name
        Scheda1.Visible = False
    End If
End Function
' 01/01/2027: apre l'inserimento risultati con tutta la batteria visibile
' (maschera RisultatiPerBatteria). Si puo' mettere in una voce di menu con
' l'azione  =RisultatiMeetingPerBatteria()
Function RisultatiMeetingPerBatteria()
    Dim Scheda1 As Form
    If DCount("CodiceAtleta", "QryMeetingGareIscrizioni") = 0 Then
        Beep
        MsgBox "Attenzione non è presente nessuna iscrizione"
        Exit Function
    End If
    On Error Resume Next
    Set Scheda1 = Screen.ActiveForm
    If Err.Number <> 0 Then
        On Error GoTo 0
        DoCmd.OpenForm "RisultatiPerBatteria"
    ElseIf Scheda1.Name = "RisultatiPerBatteria" Then
        Exit Function                         ' e' gia' aperta
    Else
        On Error GoTo 0
        Scheda1.Visible = False
        DoCmd.OpenForm "RisultatiPerBatteria", , , , , , Scheda1.Name
    End If
End Function
Function VRIStaffette()
    On Error Resume Next
    If DCount("IdGaraLocalità", "QGarePerLocalità", "Staffetta = -1") > 0 Then
        Dim Scheda1 As Form
        Set Scheda1 = Screen.ActiveForm
        If Err > 0 Then
            DoCmd.OpenForm "StaffetteRisultati", , , "Turno = " & Forms!ImpostaLocalitàMeeting!Turno
        Else
            DoCmd.OpenForm "StaffetteRisultati", , , "Turno = " & Forms!ImpostaLocalitàMeeting!Turno, , , Scheda1.Name
            Scheda1.Visible = False
        End If
    Else
        MsgBox "ATTENZIONE!!!" & vbCrLf & "Non è presente alcuna staffetta nel programma gare del turno selezionato", vbExclamation, "Nessuna Gara"
    End If
End Function
Function StampaSocietàIscritte()
    Call AggTabelleSocietaiscritte
    DoCmd.OpenReport "SocietàIscritteTot", A_PREVIEW
End Function
Sub AggTabelleSocietaiscritte()
    DoCmd.Echo False
    DoCmd.SetWarnings False

    DoCmd.OpenQuery "MeetingConteggioAtletiFemmine"
    DoCmd.OpenQuery "MeetingConteggioAtletiFemmineTot"
    DoCmd.OpenQuery "MeetingConteggioAtletiFemmineTotAgonisti"
    DoCmd.OpenQuery "MeetingConteggioAtletiFemmineTotMaster"
    DoCmd.OpenQuery "MeetingConteggioAtletiMaschi"
    DoCmd.OpenQuery "MeetingConteggioAtletiMaschiTot"
    DoCmd.OpenQuery "MeetingConteggioAtletiMaschiTotAgonisti"
    DoCmd.OpenQuery "MeetingConteggioAtletiMaschiTotMaster"
    DoCmd.OpenQuery "MeetingConteggioGareFemmine"
    DoCmd.OpenQuery "MeetingConteggioGareMaschi"
    DoCmd.OpenQuery "ConteggioStaffetteF"
    DoCmd.OpenQuery "ConteggioStaffetteM"
    DoCmd.OpenQuery "ConteggioStaffetteZ"
    DoCmd.Echo True
End Sub
Function Medagliere()
    DoCmd.OpenReport "VerificaMedaglie", A_PREVIEW
End Function
Function ClassificaStagionaleSocietà()
    Dim db As Object
    Dim qdfClassifica As Object
    Dim rcsClassifica As Object
    Dim k As Integer
    Dim i As Integer
    Dim x As Integer
    Dim Temp As Long
    Dim tempfascia As Integer
    Dim risposta As Integer

    DoCmd.SetWarnings False
    CurrentDb.Execute "DELETE * FROM ClassificaStagionale"
    CurrentDb.Execute "DELETE * FROM NumProveStagionale"
    CurrentDb.Execute "DELETE * FROM SocietaPerLocalita"
    Set db = CurrentDb()
    Set qdfClassifica = db.QueryDefs("QCmdClassificaStagionale")
    qdfClassifica.Parameters("CampionatoImp") = Forms!ClassificaStagionale!TipoCampionato
    qdfClassifica.Parameters("[Forms]![ClassificaStagionale]![MaggiorazioneBonus]") = Forms!ClassificaStagionale!MaggiorazioneBonus
    qdfClassifica.Parameters("[Forms]![ClassificaStagionale]![ProveBonus]") = Forms!ClassificaStagionale!ProveBonus
    Forms!inizio!Parametro1 = UltimaDataStagione 'Forms!ClassificaStagionale!UltimaData
    Call AggFasceUisp
    qdfClassifica.Execute
    DoCmd.OpenQuery "cmdAccodaSocietaPerLocalita" 'conteggio manifestazioni della societa per assegnazione bonus 10% in tabella SocietaPeLocalita
    DoCmd.OpenQuery "cmdAccodaNumProveStagionale" 'accoda numero prove classifica stagionale in tabella NumProveStagionale per successivo aggiornamento tabella classificaStagionale
    DoCmd.OpenQuery "cmdAggNumProveStagionale" 'aggiorno numero prove stagionali in tabella ClassificaStagionale
    DoCmd.OpenQuery "cmdAggClassificaStagionale" 'aggiorno bonus e punteggio totale

    Set rcsClassifica = db.OpenRecordset("ClassificaStagionale")
    If Not rcsClassifica.EOF Then
        Do Until rcsClassifica.EOF
            i = 0
            tempfascia = rcsClassifica!IdFascia
            Do While rcsClassifica!IdFascia = tempfascia
                i = i + 1
                'If RcsClassifica!Punteggio < Temp Then
                    x = i
                    Temp = rcsClassifica!Punteggio
                    rcsClassifica.Edit
                    rcsClassifica!Piazzamento = i
                    rcsClassifica.Update
                'Else
                    'RcsClassifica.Edit
                    'RcsClassifica!Piazzamento = X
                    'RcsClassifica.Update
                'End If
                rcsClassifica.MoveNext
                If rcsClassifica.EOF Then
                    Exit Do
                End If
            Loop
        Loop
        rcsClassifica.Close
        qdfClassifica.Close
        CurrentDb.Execute "DELETE * FROM NumProveStagionale"
        CurrentDb.Execute "DELETE * FROM SocietaPerLocalita"
        Dim DocName As String
        DocName = "ClassificaStagionale"
        DoCmd.OpenReport DocName, A_PREVIEW
    Else
        Beep
        risposta = MsgBox("Attenzione classifica stagionale non stampabile. Premere 'OK' per proseguire.", vbOKOnly, "Classifca non stampabile")
    End If
    DoCmd.SetWarnings True
End Function
Function VisualizzaclassificaStagionale()
    On Error Resume Next
    Dim Scheda1 As Form
    Set Scheda1 = Screen.ActiveForm
    If Err > 0 Then
        DoCmd.OpenForm "ClassificaStagionale"
    Else
        DoCmd.OpenForm "ClassificaStagionale", , , , , , Scheda1.Name
        Scheda1.Visible = False
    End If
End Function
Function ClassificaStagionaleHtml(TitoloRiga1 As String, TitoloRiga2 As String)
    Dim RigaHtml As String
    Dim RigaTitoli As String
    Dim db As Object
    Dim rcsClassifica As Object
    Dim Organizzazione As String
    Dim Percorso As String
    Dim NomeFile As String
    Dim numeroRiga As Integer
    Dim PosizioneFine As Integer
    Dim FasciaTemp As Integer

    On Error Resume Next
    Organizzazione = DLookup("Società", "Società", "CodSocietà = '" & [Forms]![ImpostaLocalitàMeeting]![Organizzazione] & "'")
    On Error GoTo 0
    Percorso = PercorsoDatabase & "AppoggioFile\"
    If Dir(Percorso, vbDirectory) = "" Then
        MkDir (Percorso)
    End If

    NomeFile = Percorso & "\ClassificheStagionali.htm" '& Forms!ImpostaLocalitàmeeting!CercaLocalità.Column(1)
    'PosizioneFine = InStr(1, NomeFile, " ", vbTextCompare)
    'If PosizioneFine > 0 Then
        'NomeFile = Mid(NomeFile, 1, PosizioneFine - 1)
    'End If
    'NomeFile = NomeFile & "_ClStag.htm"
    On Error Resume Next
    Kill NomeFile
    Open NomeFile For Output As #1

    RigaHtml = RigaHtml & "<HTML>" & vbCrLf
    RigaHtml = RigaHtml & "<HEAD>" & vbCrLf
    RigaHtml = RigaHtml & "<META HTTP-EQUIV='Content-Type' CONTENT='text/html;charset=windows-1252'>" & vbCrLf
    RigaHtml = RigaHtml & "<TITLE>Report Classifica Stagionale DB-Meeting</TITLE>" & vbCrLf
    RigaHtml = RigaHtml & "</HEAD>" & vbCrLf
    RigaHtml = RigaHtml & "<BODY>" & vbCrLf
    RigaHtml = RigaHtml & "<TABLE STYLE='font-size:8pt;font-weight:bold'>" & vbCrLf
    RigaHtml = RigaHtml & "<TR><TD WIDTH=265 >Software -- 'DBMEETING' -- ® by F.B.</TD>" & vbCrLf
    RigaHtml = RigaHtml & "<TD WIDTH=445  ALIGN=right >Società organizzatrice " & Organizzazione & "</TD></TR>" & vbCrLf
    RigaHtml = RigaHtml & "</TABLE>" & vbCrLf
    RigaHtml = RigaHtml & "<p>" & vbCrLf
    RigaHtml = RigaHtml & "<TABLE STYLE='width:720;font-size:12pt;font-weight:bold;text-decoration:underline'>" & vbCrLf
    RigaHtml = RigaHtml & "<TR><TD align=center>" & TitoloRiga1 & "</TD></TR>" & vbCrLf
    RigaHtml = RigaHtml & "</TABLE>" & vbCrLf
    RigaHtml = RigaHtml & "<TABLE STYLE='width:720;font-size:10pt;font-weight:bold'>" & vbCrLf
    RigaHtml = RigaHtml & "<TR><TD align=center>" & TitoloRiga2 & "</TD></TR>" & vbCrLf
    RigaHtml = RigaHtml & "</TABLE>" & vbCrLf
    RigaHtml = RigaHtml & "<p>" & vbCrLf
    RigaHtml = RigaHtml & "<p>" & vbCrLf

    Print #1, RigaHtml
    RigaHtml = ""

    RigaTitoli = RigaTitoli & "<TABLE STYLE='width:670;font-size:10pt;font-weight:bold'>" & vbCrLf
    RigaTitoli = RigaTitoli & "<TR><TD WIDTH=20 ALIGN=LEFT>Ord</TD>" & vbCrLf
    RigaTitoli = RigaTitoli & "<TD WIDTH=260 ALIGN=LEFT>Societ&agrave;</TD>" & vbCrLf
    RigaTitoli = RigaTitoli & "<TD WIDTH=30 ALIGN=RIGHT>Punti </TD>" & vbCrLf
    RigaTitoli = RigaTitoli & "<TD WIDTH=20 ALIGN=RIGHT>Oro</TD>" & vbCrLf
    RigaTitoli = RigaTitoli & "<TD WIDTH=20 ALIGN=RIGHT>Arg</TD>" & vbCrLf
    RigaTitoli = RigaTitoli & "<TD WIDTH=20 ALIGN=RIGHT>Bro</TD></TR>" & vbCrLf
    RigaTitoli = RigaTitoli & "</TABLE>" & vbCrLf
    RigaTitoli = RigaTitoli & "<HR WIDHT=670 NOSHADE>" & vbCrLf
    RigaHtml = RigaTitoli

    Set db = CurrentDb()
    Set rcsClassifica = db.OpenRecordset("ClassificaStagionale")
    Do Until rcsClassifica.EOF
        FasciaTemp = rcsClassifica!IdFascia
        RigaHtml = RigaHtml & "<TABLE  STYLE='width:200;background-color:Silver;font-size=8pt;Font-weight=bold' bordercolordark=Black border=2 bordercolorlight=White bgcolor=Silver>" & vbCrLf
        RigaHtml = RigaHtml & "<TR><TD WIDTH=200>" & rcsClassifica!DescFascia & "</TD></TR>" & vbCrLf
        RigaHtml = RigaHtml & "</TABLE>" & vbCrLf
        Do While rcsClassifica!IdFascia = FasciaTemp
            numeroRiga = numeroRiga + 1
            If numeroRiga Mod 2 = 0 Then
                RigaHtml = RigaHtml & "<TABLE  STYLE='width:670;font-size=11pt;background-color:#e0ffff'>" & vbCrLf
            Else
                RigaHtml = RigaHtml & "<TABLE  STYLE='width:670;font-size=11pt'>" & vbCrLf
            End If
            RigaHtml = RigaHtml & "<TR><TD WIDTH=20 >" & rcsClassifica!Piazzamento & ")</TD>" & vbCrLf
            RigaHtml = RigaHtml & "<TD WIDTH=260 >" & Format(rcsClassifica!Società, ">") & "</TD>" & vbCrLf
            RigaHtml = RigaHtml & "<TD WIDTH=30  ALIGN=middle >" & rcsClassifica!Punteggio & "</TD>" & vbCrLf
            RigaHtml = RigaHtml & "<TD WIDTH=20  ALIGN=RIGHT>" & rcsClassifica!Oro & "</TD>" & vbCrLf
            RigaHtml = RigaHtml & "<TD WIDTH=20  ALIGN=RIGHT>" & rcsClassifica!Argento & "</TD>" & vbCrLf
            RigaHtml = RigaHtml & "<TD WIDTH=20  ALIGN=RIGHT>" & rcsClassifica!Bronzo & "</TD></TR>" & vbCrLf
            RigaHtml = RigaHtml & "</TABLE>" & vbCrLf
            Print #1, RigaHtml
            RigaHtml = ""
            rcsClassifica.MoveNext
            If rcsClassifica.EOF Then
                Exit Do
            End If
        Loop
    Loop
    Close #1
    rcsClassifica.Close
End Function
Function AnagraficaGare()
    On Error Resume Next
    Dim Scheda1 As Form
    Set Scheda1 = Screen.ActiveForm
    If Err > 0 Then
        DoCmd.OpenForm "Anagraficagare", acFormDS
    Else
        DoCmd.OpenForm "Anagraficagare", acFormDS, , , , , Scheda1.Name
        Scheda1.Visible = False
    End If
End Function
Function VisImpostaStagione()
    On Error Resume Next
    Dim Scheda1 As Form
    Set Scheda1 = Screen.ActiveForm
    If Err > 0 Then
        DoCmd.OpenForm "ImpostaStagione"
    Else
        DoCmd.OpenForm "Impostastagione", , , , , , Scheda1.Name
        Scheda1.Visible = False
    End If
End Function
Function VisCollegaTabelle()
    On Error Resume Next
    Dim Scheda1 As Form
    Set Scheda1 = Screen.ActiveForm
    If Err > 0 Then
        DoCmd.OpenForm "CollegaTabelle"
    Else
        DoCmd.OpenForm "CollegaTabelle", , , , , , Scheda1.Name
        Scheda1.Visible = False
    End If
End Function
Function CorreggiIMStringa(Stringa As String)
    Dim Controllo As String
    Dim lunghezza As String
    Dim valore As String
    Dim ValoreFinale As String
    Dim i As Integer

    Controllo = Stringa
    lunghezza = Len(Controllo)
    valore = UCase(mID$(Controllo, 1, 1))
    ValoreFinale = ValoreFinale & valore
    For i = 2 To lunghezza
        valore = mID$(Controllo, i, 1)

        'If Valore = Chr$(39) Or Valore = Chr$(146) Or Valore = Chr$(46) Then 'Apostrofo o punto
            'ValoreFinale = ValoreFinale & Valore
            'I = I + 1
            'Valore = Mid$(Controllo, I, 1)
            'If Valore <> Chr$(32) Then 'Spazio
                'Valore = UCase(Mid$(Controllo, I, 1))
                'ValoreFinale = ValoreFinale & Valore
                'I = I + 1
                'Valore = Mid$(Controllo, I, 1)
            'End If
        'End If
        If valore = Chr$(39) Or valore = Chr$(146) Or valore = Chr$(46) Then 'Apostrofo o punto
            ValoreFinale = ValoreFinale & valore
            i = i + 1
            valore = mID$(Controllo, i, 1)
            If valore <> Chr$(32) Then
                valore = UCase(mID$(Controllo, i, 1))
                ValoreFinale = ValoreFinale & valore
                i = i + 1
                valore = mID$(Controllo, i, 1)
            Else
                ValoreFinale = ValoreFinale & valore
                i = i + 1
                valore = UCase(mID$(Controllo, i, 1))
                ValoreFinale = ValoreFinale & valore
                i = i + 1
                valore = mID$(Controllo, i, 1)
            End If
        End If
        If valore = Chr$(94) Then
            i = i + 1
            valore = mID$(Controllo, i, 1)
            Do Until valore = Chr$(94)
                ValoreFinale = ValoreFinale & valore
                i = i + 1
                valore = mID$(Controllo, i, 1)
            Loop
            i = i + 1
            valore = mID$(Controllo, i, 1)
        End If
        If valore <> Chr$(32) Then
            valore = LCase(mID$(Controllo, i, 1))
            ValoreFinale = ValoreFinale & valore
        Else
            ValoreFinale = ValoreFinale & valore
            Do While valore = Chr$(32)
                i = i + 1
                valore = UCase(mID$(Controllo, i, 1))
            Loop
            If valore = Chr$(94) Then
                i = i + 1
                valore = mID$(Controllo, i, 1)
                Do Until valore = Chr$(94)
                    ValoreFinale = ValoreFinale & valore
                    i = i + 1
                    valore = mID$(Controllo, i, 1)
                Loop
                i = i + 1
                valore = mID$(Controllo, i, 1)
            End If
            ValoreFinale = ValoreFinale & valore
        End If
        If valore = Chr$(40) Then
            Do Until valore = Chr$(41)
                i = i + 1
                valore = UCase(mID$(Controllo, i, 1))
                Do While valore = Chr$(32)
                    i = i + 1
                    valore = UCase(mID$(Controllo, i, 1))
                Loop
                ValoreFinale = ValoreFinale & valore
            Loop
        End If
    Next i
    CorreggiIMStringa = ValoreFinale
End Function
Sub CancIscrizioniNulle()
    CurrentDb.Execute "delete * from IscrizioniNulle"
    DoCmd.OpenQuery ("QCmdAccodaIscrizioniNulle")
    DoCmd.OpenQuery ("QCmdCancIscrizioniNulle")
End Sub
Sub AggiornaIdGareComuni(ByVal IdLocalità As Long)
    Dim CancIdGare As Object
    Set CancIdGare = CreateObject("ADODB.Command")   ' late binding (era: As New ADODB.Command)
    Dim AccodaIdGare As Object
    Set AccodaIdGare = CreateObject("ADODB.Command")   ' late binding (era: As New ADODB.Command)
    Dim CancIdGareTxt As String
    Dim AccodaIdGareTxt As String

    DoCmd.SetWarnings False
    CancIdGareTxt = "DELETE * FROM IdgaraLocalità WHERE IdGaraLocalità.IdLocalità = " & IdLocalità & ";"
    Set CancIdGare.ActiveConnection = CurrentProject.Connection
    CancIdGare.CommandText = CancIdGareTxt
    CancIdGare.Execute
    CancIdGareTxt = "INSERT INTO IdGaraLocalità ( IdLocalità, IdGara, Sesso, CategoriaI, CategoriaF, Turno, GaraNum, Id )"
    CancIdGareTxt = CancIdGareTxt & " SELECT GareLocalità.IdLocalità, GareLocalità.IdGara, GareLocalità.Sesso, GareLocalità.CategoriaI, GareLocalità.CategoriaF, Min(GareLocalità.Turno) AS MinDiTurno, Min(GareLocalità.GaraNum) AS MinDiGaraNum, Min(GareLocalità.IdGaraLocalità) AS MinDiIdgaraLocalità"
    CancIdGareTxt = CancIdGareTxt & " FROM GareLocalità"
    CancIdGareTxt = CancIdGareTxt & " GROUP BY GareLocalità.IdLocalità, GareLocalità.IdGara, GareLocalità.Sesso, GareLocalità.CategoriaI, GareLocalità.CategoriaF, GareLocalità.CategoriaI, GareLocalità.CategoriaF"
    CancIdGareTxt = CancIdGareTxt & " HAVING GareLocalità.IdLocalità = " & [IdLocalità] & " AND Count(GareLocalità.IdgaraLocalità) > 1;"
    AccodaIdGare.ActiveConnection = CurrentProject.Connection
    AccodaIdGare.CommandText = CancIdGareTxt
    AccodaIdGare.Execute
    'DoCmd.OpenQuery "QCmdAccodaIdGaraLocalità"
    DoCmd.OpenQuery "QCmdAggIdGareComuni"
    DoCmd.SetWarnings True
End Sub
Function StampaRisultatiStaffetta(GaraNum As Long, Id As Long)
    Dim db As Object
    Dim RisultatiQ As Object
    Dim Risultati As Object
    Dim Ristampa As Boolean
    Dim risposta As Integer
    Dim DocName As String
    Dim i As Integer
    Dim x As Integer
    Dim Temp As Double
    Dim SessoTemp As String
    Dim CategoriaTemp As String
    Dim Messaggio As String
    Dim QdfCalcolaPunteggio As Object
    Dim QdfPariMerito As Object
    Dim RcsPariMerito As Object
    Dim QdfAggPuntiPariMerito As Object
    Dim PunteggioTemp As Single
    Dim PunteggioTemp2 As Single
    Dim QdfPunteggioTipoAtleta As Object
    Dim GraduatoriaMax As Integer
    Dim numStaffette As Integer

    DoCmd.SetWarnings False
    DoCmd.Echo False
    CurrentDb.Execute "delete * from StaffetteResetRecordAnomali"
    DoCmd.OpenQuery "cmdCreaStaffetteResetRecordAnomali"
    DoCmd.OpenQuery "cmdResetPrimatiAnomaliStaffette_1"
    DoCmd.OpenQuery "cmdResetPrimatiAnomaliStaffette_2"
    CurrentDb.Execute "delete * from StaffetteResetRecordAnomali"
    GraduatoriaMax = Nz(DMax("Graduatoria", "PunteggiStaffette", "IdLocalità = " & Forms!ImpostaLocalitàMeeting!CercaLocalità), 0)
    DocName = "ReportStaffetteRisultati"
    Set db = CurrentDb()
    DoCmd.OpenQuery ("QCmdAggPiazzamento")
    Set RisultatiQ = db.QueryDefs("QStaffette")
    RisultatiQ.Parameters("GaraImp") = Id
    RisultatiQ.Parameters("[forms]![Parametri]![Regione]") = Forms!Parametri!Regione
    Set Risultati = RisultatiQ.OpenRecordset()
    'If Not Risultati.EOF Then
        Do Until Risultati.EOF
        SessoTemp = Risultati!Sesso
        Do While Risultati!Sesso = SessoTemp
            CategoriaTemp = Risultati!CategoriaStaffetta
            i = 1
            Temp = 0
            Do While Risultati!CategoriaStaffetta = CategoriaTemp
                If Risultati!TempoStaffetta > Temp Then
                    x = i
                    Risultati.Edit
                    Risultati!Piazzamento = x
                    If Forms!LocalitàDati!TipoPunteggio = 2 Then
                        Risultati!Punteggio = 0
                    End If
                    Risultati.Update
                    Temp = Risultati!TempoStaffetta
                Else
                    Risultati.Edit
                    Risultati!Piazzamento = x
                    If Forms!LocalitàDati!TipoPunteggio = 2 Then
                        Risultati!Punteggio = 0
                    End If
                    Risultati.Update
                End If
                i = i + 1
                Risultati.MoveNext
                If Risultati.EOF Then
                    Exit Do
                End If
            Loop
            If Risultati.EOF Then
                Exit Do
            End If
        Loop
        If Risultati.EOF Then
            Exit Do
        End If
    Loop
    'Dim QdfCompilaNComunicato As Object
    'Set QdfCompilaNComunicato = db.QueryDefs("QcmdCompilaNComunicato")
    'QdfCompilaNComunicato.Parameters("GaraImp") = GaraNum
    'QdfCompilaNComunicato.Execute
    'QdfCompilaNComunicato.Close
    If Forms!LocalitàDati!TipoPunteggio = 2 Then
        DoCmd.OpenQuery ("QryCalcolaPunteggioStaffette")
        DoCmd.OpenQuery ("QryCalcolaPunteggioStaffette2")

        Set QdfPariMerito = db.QueryDefs("QryPariMeritoStaff")
        QdfPariMerito.Parameters("GaraImp") = Id
        QdfPariMerito.Parameters("PiazzamentoImp") = GraduatoriaMax
        Set RcsPariMerito = QdfPariMerito.OpenRecordset()
        Do Until RcsPariMerito.EOF
            PunteggioTemp = 0
            For i = 1 To RcsPariMerito!PariMerito

                Select Case RcsPariMerito!TipoAtleta
                    Case "A"
                        If RcsPariMerito!Piazzamento + i - 1 <= GraduatoriaMax Then
                            PunteggioTemp = PunteggioTemp + DLookup("Punteggio2", "PunteggiStaffette", "IdLocalità = " & Forms!ImpostaLocalitàMeeting!CercaLocalità & " and Graduatoria = " & RcsPariMerito!Piazzamento + i - 1)
                        Else
                            PunteggioTemp = PunteggioTemp + Forms!LocalitàDati!PunteggioMinimoStaffette2
                        End If
                    Case "M"
                        If RcsPariMerito!Piazzamento + i - 1 <= GraduatoriaMax Then
                            PunteggioTemp = PunteggioTemp + DLookup("Punteggio", "PunteggiStaffette", "IdLocalità = " & Forms!ImpostaLocalitàMeeting!CercaLocalità & " and Graduatoria = " & RcsPariMerito!Piazzamento + i - 1)
                        Else
                            PunteggioTemp = PunteggioTemp + Forms!LocalitàDati!PunteggioMinimoStaffette
                        End If
                End Select
            Next i
            Set QdfAggPuntiPariMerito = db.QueryDefs("QCmdAggPuntiPariMeritoStaff")
            QdfAggPuntiPariMerito.Parameters("CategoriaImp") = RcsPariMerito!Categoria
            QdfAggPuntiPariMerito.Parameters("SessoImp") = RcsPariMerito!Sesso
            QdfAggPuntiPariMerito.Parameters("GaraImp") = Id
            QdfAggPuntiPariMerito.Parameters("PiazzamentoImp") = RcsPariMerito!Piazzamento
            QdfAggPuntiPariMerito.Parameters("PunteggioImp") = (PunteggioTemp / RcsPariMerito!PariMerito)
            QdfAggPuntiPariMerito.Execute
            QdfAggPuntiPariMerito.Close
            RcsPariMerito.MoveNext
        Loop
        DoCmd.OpenQuery ("QryCalcolaPunteggioStaffetteJolly")
    End If


    If Forms!LocalitàDati!coefficientePunti Then
        DoCmd.SetWarnings False
        CurrentDb.Execute "delete * from CoefficientiStaffette"
        DoCmd.OpenQuery "cmdAccodaCoefficientiStaffette"
        DoCmd.OpenQuery "QryCalcolaPunteggioStaffetteCoefficientiAgonisti"
        DoCmd.OpenQuery "QryCalcolaPunteggioStaffetteCoefficientiMaster"
    End If

    numStaffette = Nz(Forms!LocalitàDati!NumStaffetteDuplicateValide, 1)
    Call AzzeraPunteggiStaffette_Duplicate(numStaffette) 'punteggio solo ad num staffette per società/sesso/categoria definite in impostazioni località
    'DoCmd.OpenReport DocName, A_PREVIEW
    DoCmd.Echo True

    Dim QAggFlagStampato As Object
    Set QAggFlagStampato = db.QueryDefs("QAggFlagStampato")
    QAggFlagStampato.Parameters("GaraImp") = GaraNum
    QAggFlagStampato.Execute
    QAggFlagStampato.Close
    Risultati.Close
    RisultatiQ.Close
End Function
Function StartListTxt()
    Dim db As Object
    Dim QdefStartList As Object
    Dim RcsStartList As Object
    Dim NomeFile As String
    Dim RecordGara
    Dim Percorso As String
    Dim lunghezza As Integer
    Dim Differenza As Integer
    Dim GaraTemp As String
    Dim CategoriaTemp As String
    Dim DescLocalità As String
    Dim StringaGara As String
    Dim OrdinePartenza As Integer
    Dim SessoTemp As String

    Dim Riga1DescLocalità As String
    Dim Riga2DescLocalità As String
    Dim DescLocalità1 As String
    Dim DescLocalità2 As String
    Dim DescLocalità3 As String
    Dim RcsSocietà As Object

    Dim TotSoc As Integer
    Dim TotIsF As Integer
    Dim TotIsM As Integer
    Dim TotGaF As Integer
    Dim TotGaM As Integer
    Dim TotIs As Integer
    Dim TotGa As Integer
    Dim turnoTemp As Integer
    Dim cronoTemp As Integer

On Error GoTo Error_StartList
    DescLocalità = DLookup("Descrizione", "Località", "IdLocalità = " & Forms!ImpostaLocalitàMeeting!CercaLocalità)
    Riga1DescLocalità = InStr(1, DescLocalità, Chr(13))
    If Riga1DescLocalità <> 0 Then
        DescLocalità1 = Left(DescLocalità, Riga1DescLocalità - 1)
        Riga2DescLocalità = InStr(Riga1DescLocalità + 1, DescLocalità, Chr(13))
        If Riga2DescLocalità <> 0 Then
            DescLocalità2 = mID(DescLocalità, Riga1DescLocalità + 2, (Riga2DescLocalità - (Riga1DescLocalità + 2)))
            DescLocalità3 = mID(DescLocalità, Riga2DescLocalità + 2)
        Else
            DescLocalità2 = mID(DescLocalità, Riga1DescLocalità + 2)
            DescLocalità3 = ""
        End If
    Else
        DescLocalità1 = DescLocalità
        DescLocalità2 = ""
        DescLocalità3 = ""
    End If

    Set db = CurrentDb()
    Percorso = PercorsoDatabase & "AppoggioFile\"
    NomeFile = Forms!ImpostaLocalitàMeeting!CercaLocalità.Column(1)
    NomeFile = Replace(NomeFile, ".", "")
    NomeFile = Replace(NomeFile, " ", "")
    NomeFile = Replace(NomeFile, "'", "")
    NomeFile = Replace(NomeFile, """", "")
    NomeFile = Replace(NomeFile, "/", "-")
    NomeFile = Replace(NomeFile, "\", "-")
    NomeFile = NomeFile & ".txt"
    NomeFile = Percorso & NomeFile

    Open NomeFile For Output As #1
    Print #1, ""
    Print #1, DescLocalità1
    Print #1, DescLocalità2
    Print #1, DescLocalità3

    Print #1, "---------------------------------------------------------------------------"
    Print #1, "               ----          ELENCO SOCIETA'         ----"
    Print #1, ""
    Print #1, "Reg Societa                         NrF    NrM    TotI   GrF    GrM    TotG"
    Print #1, "---------------------------------------------------------------------------"
    Print #1, ""
    Set RcsSocietà = CreateObject("ADODB.Recordset")
    CurrentProject.Connection.MeetingRiepilogoStatisticoTot Forms!ImpostaLocalitàMeeting!CercaLocalità, RcsSocietà
    'RcsSocietà.Open "MeetingRiepilogoStatisticoTot", CurrentProject.Connection, , , adCmdTableDirect
    If Not RcsSocietà.EOF Then
        Dim Regione As String
        If RcsSocietà!Straniera Then
            Regione = RcsSocietà!Regione
        Else
            Regione = RcsSocietà!Codice
        End If
    End If
    Do Until RcsSocietà.EOF
        If RcsSocietà!Straniera Then
            If Regione <> RcsSocietà!Regione Then
                Print #1, ""
                Regione = RcsSocietà!Regione
            End If
        Else
            If Regione <> RcsSocietà!Codice Then
                Print #1, ""
                Regione = RcsSocietà!Codice
            End If
        End If
        RecordGara = Regione & " "
        lunghezza = Len(RcsSocietà!Denominazione)
        Differenza = 26 - lunghezza
        If Differenza < 0 Then Differenza = 0
        RecordGara = RecordGara & Left(RcsSocietà!Denominazione, 26) & String(Differenza, " ") & " "
        RecordGara = RecordGara & String(6 - Len(RcsSocietà!NrF), " ") & RcsSocietà!NrF & " "
        RecordGara = RecordGara & String(6 - Len(RcsSocietà!NrM), " ") & RcsSocietà!NrM & " "
        RecordGara = RecordGara & String(6 - Len(RcsSocietà!Tot), " ") & RcsSocietà!Tot & " "
        RecordGara = RecordGara & String(6 - Len(RcsSocietà!PrGrF), " ") & RcsSocietà!PrGrF & " "
        RecordGara = RecordGara & String(6 - Len(RcsSocietà!PrGrM), " ") & RcsSocietà!PrGrM & " "
        RecordGara = RecordGara & String(6 - Len(RcsSocietà!TotPG), " ") & RcsSocietà!TotPG & " "
        Print #1, RecordGara
        RecordGara = Null
        TotIsF = TotIsF + RcsSocietà!NrF
        TotIsM = TotIsM + RcsSocietà!NrM
        TotGaF = TotGaF + RcsSocietà!PrGrF
        TotGaM = TotGaM + RcsSocietà!PrGrM
        TotSoc = TotSoc + 1
        RcsSocietà.MoveNext
    Loop
    TotIs = TotIsF + TotIsM
    TotGa = TotGaF + TotGaM
    Print #1, "-------------------------------------------------------------------------------"
    RecordGara = RecordGara & "Totale società iscritte " & String(3 - Len(CStr(TotSoc)), " ") & TotSoc & "    "
    RecordGara = RecordGara & String(6 - Len(CStr(TotIsF)), " ") & TotIsF & " "
    RecordGara = RecordGara & String(6 - Len(CStr(TotIsM)), " ") & TotIsM & " "
    RecordGara = RecordGara & String(6 - Len(CStr(TotIs)), " ") & TotIs & " "
    RecordGara = RecordGara & String(6 - Len(CStr(TotGaF)), " ") & TotGaF & " "
    RecordGara = RecordGara & String(6 - Len(CStr(TotGaM)), " ") & TotGaM & " "
    RecordGara = RecordGara & String(6 - Len(CStr(TotGa)), " ") & TotGa & " "
    Print #1, RecordGara

    RecordGara = Null
    Print #1, ""
    Print #1, ""
    Print #1, ""
    Print #1, DescLocalità1
    Print #1, DescLocalità2
    Print #1, DescLocalità3
    Print #1, ""
    Print #1, ""
    Print #1, "                         ----          PROGRAMMA GARE          ----"
    Set QdefStartList = db.QueryDefs("QryStartList")
    QdefStartList.Parameters("Forms!ImpostaLocalitàMeeting!CercaLocalità") = Forms!ImpostaLocalitàMeeting!CercaLocalità
    QdefStartList.Parameters("Forms!ProgrammaGareMeeting!StaffetteSenzaDettagli") = Forms!ProgrammaGareMeeting!StaffetteSenzaDettagli
    QdefStartList.Parameters("Forms!ProgrammaGareMeeting!ColonnaCorsia") = Forms!ProgrammaGareMeeting!ColonnaCorsia
    Set RcsStartList = QdefStartList.OpenRecordset()
    Do Until RcsStartList.EOF
        GaraTemp = RcsStartList!Descgara
        turnoTemp = RcsStartList!Turno
        Print #1, ""
        Print #1, "--------------------------------------------------------------------------------"
        Print #1, "   ---   " & RcsStartList!Descgara & " - Turno n. " & turnoTemp & "  ---        "
        Print #1, "--------------------------------------------------------------------------------"
        Do While GaraTemp = RcsStartList!Descgara And turnoTemp = RcsStartList!Turno
            cronoTemp = RcsStartList!SerieCrono
            If cronoTemp > 0 Then
                Print #1, "--------------------------- Cronologico " & RcsStartList!SerieCrono & " --------------------------------------"
            End If
            Do While GaraTemp = RcsStartList!Descgara And turnoTemp = RcsStartList!Turno And cronoTemp = RcsStartList!SerieCrono
            'SessoTemp = RcsStartList!Sesso
            'Do While SessoTemp = RcsStartList!Sesso
                CategoriaTemp = RcsStartList!OrdineCategoria
                OrdinePartenza = 0
                Do While CategoriaTemp = RcsStartList!OrdineCategoria And GaraTemp = RcsStartList!Descgara And cronoTemp = RcsStartList!SerieCrono 'And SessoTemp = RcsStartList!Sesso
                    OrdinePartenza = OrdinePartenza + 1
                    lunghezza = Len(Format(OrdinePartenza, "0"))
                    Differenza = 3 - lunghezza
                    RecordGara = OrdinePartenza & String(Differenza, " ") & " "
                    lunghezza = Len(RcsStartList!Atleta)
                    If Not RcsStartList!Staffetta Then
                        Differenza = 25 - lunghezza
                    Else
                        Differenza = 35 - lunghezza
                    End If
                    RecordGara = RecordGara & Format(RcsStartList!Atleta, ">") & String(Differenza, " ") & " "
                    If Not RcsStartList!Staffetta Then
                        RecordGara = RecordGara & RcsStartList!Sesso & " "
                    Else
                        RecordGara = RecordGara & " "
                    End If
                    lunghezza = Len(RcsStartList!DescCategoria)
                    If lunghezza <= 5 Then
                        Differenza = 5 - lunghezza
                    Else
                        Differenza = 0
                    End If
                    RecordGara = RecordGara & RcsStartList!DescCategoria & String(Differenza, " ") & " "
                    If Not RcsStartList!Staffetta Then
                        lunghezza = Len(RcsStartList!Società)
                        Differenza = 33 - lunghezza
                        RecordGara = RecordGara & RcsStartList!Società & String(Differenza, " ") & " "
                        RecordGara = RecordGara & RcsStartList!TempoIscrizione
                        If Forms!LocalitàDati!ClassificaVeterani Then
                            If RcsStartList!Veterano Then
                                RecordGara = RecordGara & " vet"
                            End If
                        End If

                    Else
                        Differenza = 75 - Len(RecordGara)
                        RecordGara = RecordGara & String(Differenza, " ") & RcsStartList!TempoIscrizione
                        If RcsStartList!AtletiStaffetta <> "" Then
                            RecordGara = RecordGara & vbCrLf & "      " & RcsStartList!AtletiStaffetta & vbCrLf
                        End If
                    End If
                    Print #1, RecordGara
                    RecordGara = Null
                    RcsStartList.MoveNext
                    If RcsStartList.EOF Then
                        Exit Do
                    End If
                Loop
                Print #1, ""
                 If RcsStartList.EOF Then
                    Exit Do
                End If
            Loop
            Print #1, ""
            If RcsStartList.EOF Then
                Exit Do
            End If
        Loop
        If RcsStartList.EOF Then
            Exit Do
        End If
    Loop
Exit_StartList:
    Close #1
    Exit Function
Error_StartList:
    DoCmd.Echo True
    RegistraEvento "Nuoto.StartListTxt", "Errore " & Err.Number & ": " & Err.Description   ' rev. 18/12/2026
    MsgBox Err.Description
    Resume Exit_StartList
End Function
Function RisultatiTxt(Optional ByVal NomeFile As String = "")
On Error GoTo Err_Risultatitxt

    Dim db As Object
    Dim QdefRisultati As Object
    Dim rcsRisultati As Object
    Dim QdefGare As Object
    Dim QdfClSocietà As Object
    Dim rcsClsocietà As Object
    Dim qdefElencoQuery As Object
    Dim sqlString As String
    Dim RcsEleQueryStat As Object
    Dim RcsStatistica As Object
    Dim rcsGare As Object
    Dim RecordGara
    Dim Percorso As String
    Dim lunghezza As Integer
    Dim Differenza As Integer
    Dim GaraTemp As Long
    Dim CategoriaTemp As String
    Dim DescLocalità As String
    Dim StringaGara As String
    Dim Testagara As String
    Dim TestaStaffetta As String
    Dim TestaAust As String

    Dim Riga1DescLocalità As String
    Dim Riga2DescLocalità As String
    Dim DescLocalità1 As String
    Dim DescLocalità2 As String
    Dim DescLocalità3 As String
    Dim tempfascia As Integer
    Dim valore
    Dim StampaPassaggiTxt As Boolean
    Dim cmdPassaggio As Object
    Set cmdPassaggio = CreateObject("ADODB.Command")   ' late binding (era: As New ADODB.Command)
    Dim RcsPassaggio As Object
    Set RcsPassaggio = CreateObject("ADODB.Recordset")   ' late binding (era: As New ADODB.Recordset)
    Dim colonnaPunti2 As String
    Dim ColonnaCodiceAtleta As String
    Dim i As Integer

    DescLocalità = DLookup("Descrizione", "Località", "IdLocalità = " & Forms!ImpostaLocalitàMeeting!CercaLocalità)
    Riga1DescLocalità = InStr(1, DescLocalità, Chr(13))
    If Riga1DescLocalità <> 0 Then
        DescLocalità1 = Left(DescLocalità, Riga1DescLocalità - 1)
        Riga2DescLocalità = InStr(Riga1DescLocalità + 1, DescLocalità, Chr(13))
        If Riga2DescLocalità <> 0 Then
            DescLocalità2 = mID(DescLocalità, Riga1DescLocalità + 2, (Riga2DescLocalità - (Riga1DescLocalità + 2)))
            DescLocalità3 = mID(DescLocalità, Riga2DescLocalità + 2)
        Else
            DescLocalità2 = mID(DescLocalità, Riga1DescLocalità + 2)
            DescLocalità3 = ""
        End If
    Else
        DescLocalità1 = DescLocalità
        DescLocalità2 = ""
        DescLocalità3 = ""
    End If
    Close #1
    Percorso = PercorsoDatabase
    Forms!inizio!Parametro1 = 0
    Set db = CurrentDb()
    If NomeFile = "" Then
        Percorso = PercorsoDatabase & "AppoggioFile\"
        NomeFile = Format(Forms!ImpostaLocalitàMeeting!CercaLocalità.Column(1), "<")
        NomeFile = Replace(NomeFile, ".", "")
        NomeFile = Replace(NomeFile, " ", "")
        NomeFile = Replace(NomeFile, "'", "")
        NomeFile = Replace(NomeFile, """", "")
        NomeFile = Replace(NomeFile, "/", "-")
        NomeFile = Replace(NomeFile, "\", "-")
        NomeFile = Percorso & NomeFile & ".txt"
    End If
    Open NomeFile For Output As #1
    Print #1, ""
    Print #1, DescLocalità1
    Print #1, DescLocalità2
    TestaStaffetta = "    Societa                   Reg Categ   TempoTot  Primo frazionista      Tempo     Punti"
    If Forms!LocalitàDati!TipoCampionato > 2 Then
        Testagara = "   Atleta                    Cat       Societa                     Reg Tempo     Punti"
        TestaStaffetta = "    Societa                  Reg Categ    TempoTot     Punti"
    Else
        Testagara = "   Atleta                     Cat       Societa                   Tempo          Punti"
        TestaStaffetta = "    Societa                  Categ    TempoTot    Punti"
    End If
        TestaAust = "   Atleta                    Anno Societa                   Reg"

    Set QdefRisultati = db.QueryDefs("QryEsportaRisultatiTxt")
    QdefRisultati.Parameters("Forms!ImpostaLocalitàMeeting!CercaLocalità") = Forms!ImpostaLocalitàMeeting!CercaLocalità
    QdefRisultati.Parameters("[Forms]![LocalitàDati]![TipoCampionato]") = Forms!LocalitàDati!TipoCampionato

    Set rcsRisultati = QdefRisultati.OpenRecordset()
    Do Until rcsRisultati.EOF
        GaraTemp = rcsRisultati!IdGaraLocalità
        Print #1, ""
        Print #1, "----------------------------------------------------------------------------------------"
        Print #1, "   ---   " & rcsRisultati!Descgara & "   ---"
        If rcsRisultati!Staffetta = True Then
            Print #1, TestaStaffetta
        ElseIf rcsRisultati!Gara Like "aus*" Then
            Print #1, TestaAust
        Else
            Print #1, Testagara
        End If
        Print #1, "----------------------------------------------------------------------------------------"
        If Forms!StampaRiepilogoRisultati!StampaPassaggi And DCount("CodiceAtleta", "QryStampaPassaggi", "IdGaraLocalità = " & rcsRisultati!IdGaraLocalità) > 0 Then
            StampaPassaggiTxt = True
        Else
            StampaPassaggiTxt = False
        End If
        Do While GaraTemp = rcsRisultati!IdGaraLocalità
            If rcsRisultati!Gara Like "aus*" And Not rcsRisultati!Staffetta Then
                lunghezza = Len(rcsRisultati!Piazzamento)
                Differenza = 2 - lunghezza
                RecordGara = RecordGara & rcsRisultati!Piazzamento & String(Differenza, " ") & " "
                lunghezza = Len(rcsRisultati!AtletaTxt)
                Differenza = 25 - lunghezza
                If Differenza < 0 Then
                    Differenza = 0
                End If
                RecordGara = RecordGara & rcsRisultati!AtletaTxt & String(Differenza, " ") & " "
                RecordGara = RecordGara & rcsRisultati!AnnoNascita & " "
                'RecordGara = RecordGara & RcsRisultati!SessoTxt & "  "
                lunghezza = Len(rcsRisultati!NomeSocietà)
                Differenza = 25 - lunghezza
                If Differenza < 0 Then
                    Differenza = 0
                End If
                RecordGara = RecordGara & rcsRisultati!NomeSocietà & String(Differenza, " ") & " "
                If Forms!LocalitàDati!TipoCampionato > 2 Then
                    If rcsRisultati!Straniera Then
                        RecordGara = RecordGara & rcsRisultati!Nazione & " "
                    Else
                        RecordGara = RecordGara & rcsRisultati!Regione & " "
                    End If
                End If
                RecordGara = RecordGara & "         " '& RcsRisultati!TempoGaraTxt & " "
                If Not IsNull(rcsRisultati!GaraAustraliana) Then
                    lunghezza = Len(rcsRisultati!GaraAustraliana)
                    Differenza = 7 - lunghezza
                    RecordGara = RecordGara & rcsRisultati!GaraAustraliana & String(Differenza, " ") & " "
                End If
                Print #1, RecordGara
                RecordGara = Null
                If StampaPassaggiTxt Then
                    ' Late binding: il comando viene ricreato per ogni atleta, perché a fine giro
                    ' viene azzerato con Set cmdPassaggio = Nothing (prima lo ricreava 'As New' in automatico)
                    Set cmdPassaggio = CreateObject("ADODB.Command")
                    cmdPassaggio.CommandText = "qryPassaggio"
                    cmdPassaggio.ActiveConnection = CurrentProject.Connection
                    cmdPassaggio.CommandType = adCmdTable
                    cmdPassaggio.Parameters("[CodiceAtletaImp]") = rcsRisultati!CodiceAtleta
                    cmdPassaggio.Parameters("[IdGaraLocalitàImp]") = rcsRisultati!IdGaraLocalità
                    RcsPassaggio.Open cmdPassaggio
                    If Not RcsPassaggio.EOF Then
                        RecordGara = RecordGara & String(3, " ")
                        Do Until RcsPassaggio.EOF
                            RecordGara = RecordGara & RcsPassaggio!Passaggio
                            RcsPassaggio.MoveNext
                        Loop
                        Print #1, RecordGara
                        RecordGara = Null
                        Print #1, ""
                    End If
                    RcsPassaggio.Close
                    Set cmdPassaggio = Nothing
                    RecordGara = Null
                End If
                rcsRisultati.MoveNext
                If rcsRisultati.EOF Then
                    Exit Do
                End If
            Else
                CategoriaTemp = rcsRisultati!Categoria
                Do While CategoriaTemp = rcsRisultati!Categoria And GaraTemp = rcsRisultati!IdGaraLocalità
                    If rcsRisultati!Staffetta = False Then
                        Select Case Forms!LocalitàDati!TipoPunteggio2
                            Case 1
                                colonnaPunti2 = rcsRisultati!PuntiTabTxt
                            Case 2
                                colonnaPunti2 = rcsRisultati!Punteggio
                            Case Else
                                colonnaPunti2 = ""
                        End Select

                        lunghezza = Len(rcsRisultati!PiazzamentoTxt)
                        Differenza = 3 - lunghezza
                        If Differenza < 0 Then Differenza = 0
                        RecordGara = RecordGara & rcsRisultati!PiazzamentoTxt & String(Differenza, " ") & " "
                        lunghezza = Len(rcsRisultati!AtletaTxt)
                        Differenza = 25 - lunghezza
                        If Differenza < 0 Then
                            Differenza = 0
                        End If
                        RecordGara = RecordGara & rcsRisultati!AtletaTxt & String(Differenza, " ") & " "
                        RecordGara = RecordGara & rcsRisultati!DescCategoria & " "
                        RecordGara = RecordGara & rcsRisultati!AnnoNascita & "  "
                        'RecordGara = RecordGara & RcsRisultati!SessoTxt & "  "
                        lunghezza = Len(rcsRisultati!NomeSocietà)
                        Differenza = 25 - lunghezza
                        If Differenza < 0 Then
                            Differenza = 0
                        End If
                        RecordGara = RecordGara & rcsRisultati!NomeSocietà & String(Differenza, " ") & " "
                        If Forms!LocalitàDati!TipoCampionato > 2 Then
                            If rcsRisultati!Straniera Then
                                RecordGara = RecordGara & rcsRisultati!Nazione & " "
                            Else
                                RecordGara = RecordGara & rcsRisultati!Regione & " "
                            End If
                        End If
                        lunghezza = Len(Left(rcsRisultati!TempoGaraTxt, 8))
                        Differenza = 8 - lunghezza
                        If Differenza < 0 Then
                            Differenza = 0
                        End If
                        RecordGara = RecordGara & TestoColonnaTempo(rcsRisultati!TempoGaraTxt, 8) & String(Differenza, " ") & " "
                        If rcsRisultati!PunteggioTxt2 <> "" Then
                            lunghezza = Len(rcsRisultati!PunteggioTxt2)
                            Differenza = 9 - lunghezza
                            RecordGara = RecordGara & String(Differenza, " ") & rcsRisultati!PunteggioTxt2 & " "
                        Else
                            Differenza = 9
                            RecordGara = RecordGara & String(Differenza, " ") & " "
                        End If
                        lunghezza = Len(colonnaPunti2)
                        If lunghezza > 0 Then
                            Differenza = 7 - lunghezza
                            RecordGara = RecordGara & String(Differenza, " ") & colonnaPunti2 & " "
                        End If
                        RecordGara = RecordGara & rcsRisultati!DescPrimatoTxt
                        Print #1, RecordGara
                        RecordGara = Null
                        If StampaPassaggiTxt Then
                            ' Late binding: il comando viene ricreato per ogni atleta, perché a fine giro
                            ' viene azzerato con Set cmdPassaggio = Nothing (prima lo ricreava 'As New' in automatico)
                            Set cmdPassaggio = CreateObject("ADODB.Command")
                            cmdPassaggio.CommandText = "qryPassaggio"
                            cmdPassaggio.ActiveConnection = CurrentProject.Connection
                            cmdPassaggio.CommandType = adCmdTable
                            cmdPassaggio.Parameters("[CodiceAtletaImp]") = rcsRisultati!CodiceAtleta
                            cmdPassaggio.Parameters("[IdGaraLocalitàImp]") = rcsRisultati!IdGaraLocalità
                            RcsPassaggio.Open cmdPassaggio
                            If Not RcsPassaggio.EOF Then
                                'Print #1, ""
                                i = 0
                                RecordGara = RecordGara & String(3, " ")
                                Do Until RcsPassaggio.EOF
                                    i = i + 1
                                    RecordGara = RecordGara & RcsPassaggio!Passaggio
                                    If i = 3 Then
                                        Print #1, RecordGara
                                        RecordGara = Null
                                        i = 0
                                        RecordGara = RecordGara & String(3, " ")
                                    End If
                                    RcsPassaggio.MoveNext
                                Loop
                                If i > 0 Then
                                    Print #1, RecordGara
                                End If
                                RecordGara = Null
                                'Print #1, ""
                            End If
                            RcsPassaggio.Close
                            Set cmdPassaggio = Nothing
                            'Print #1, RecordGara
                            'Print #1, ""
                            RecordGara = Null
                        End If
                    Else
                        lunghezza = Len(rcsRisultati!Piazzamento)
                        Differenza = 3 - lunghezza
                        RecordGara = RecordGara & rcsRisultati!Piazzamento & String(Differenza, " ") & " "
                        lunghezza = Len(rcsRisultati!NomeSocietà)
                        Differenza = 25 - lunghezza
                        If Differenza < 0 Then
                            RecordGara = RecordGara & Left(rcsRisultati!NomeSocietà, 25) & " "
                        Else
                            RecordGara = RecordGara & rcsRisultati!NomeSocietà & String(Differenza, " ") & " "
                        End If
                        If Forms!LocalitàDati!TipoCampionato > 2 Then
                            If rcsRisultati!Straniera Then
                                RecordGara = RecordGara & rcsRisultati!Nazione & " "
                            Else
                                RecordGara = RecordGara & rcsRisultati!Regione & " "
                            End If
                        End If
                        lunghezza = Len(rcsRisultati!DescCategoria)
                        Differenza = 8 - lunghezza
                        If Differenza < 0 Then
                            Differenza = 0
                        End If
                        RecordGara = RecordGara & rcsRisultati!DescCategoria & String(Differenza, " ") & " "


                        lunghezza = Len(Left(rcsRisultati!TempoGaraTxt, 8))
                        Differenza = 8 - lunghezza
                        If Differenza < 0 Then
                            Differenza = 0
                        End If
                        RecordGara = RecordGara & TestoColonnaTempo(rcsRisultati!TempoGaraTxt, 8) & String(Differenza, " ") & " "
                        If rcsRisultati!PunteggioTxt2 <> "" Then
                            lunghezza = Len(rcsRisultati!PunteggioTxt2)
                            Differenza = 9 - lunghezza
                            RecordGara = RecordGara & String(Differenza, " ") & rcsRisultati!PunteggioTxt2 & " "
                        Else
                            Differenza = 9
                            RecordGara = RecordGara & String(Differenza, " ") & " "
                        End If

                        RecordGara = RecordGara & rcsRisultati!DescPrimatoTxt
                        Print #1, RecordGara
                        RecordGara = Null
                        lunghezza = Len(rcsRisultati!TempoFrazione1)
                        If lunghezza > 0 Then
                            RecordGara = RecordGara & String(3, " ")
                            'Lunghezza = Len(RcsRisultati!Atleta1)
                            'Differenza = 24 - Lunghezza
                            RecordGara = RecordGara & rcsRisultati!Atleta1 & "-" '& String(Differenza, " ") & " "
                            RecordGara = RecordGara & Trim(rcsRisultati!TempoFrazione1) & "-"
                            lunghezza = Len(rcsRisultati!TempoFrazione2)
                            If lunghezza > 0 Then
                                'RecordGara = RecordGara & String(3, " ")
                                'Lunghezza = Len(RcsRisultati!Atleta2)
                                'Differenza = 24 - Lunghezza
                                RecordGara = RecordGara & rcsRisultati!Atleta2 & "-" '& String(Differenza, " ") & " "
                                RecordGara = RecordGara & Trim(rcsRisultati!TempoFrazione2) & "-"
                                lunghezza = Len(rcsRisultati!TempoFrazione3)
                                If lunghezza > 0 Then
                                    'RecordGara = RecordGara & String(3, " ")
                                    'Lunghezza = Len(RcsRisultati!Atleta3)
                                    'Differenza = 24 - Lunghezza
                                    Print #1, RecordGara
                                    RecordGara = String(3, " ")
                                    RecordGara = RecordGara & rcsRisultati!Atleta3 & "-" '& String(Differenza, " ") & " "
                                    RecordGara = RecordGara & Trim(rcsRisultati!TempoFrazione3) & "-"
                                    lunghezza = Len(rcsRisultati!TempoFrazione4)
                                    If lunghezza > 0 Then
                                        'RecordGara = RecordGara & String(3, " ")
                                        'Lunghezza = Len(RcsRisultati!Atleta4)
                                        'Differenza = 24 - Lunghezza
                                        RecordGara = RecordGara & rcsRisultati!Atleta4 & "-" '& String(Differenza, " ") & " "
                                        RecordGara = RecordGara & Trim(rcsRisultati!TempoFrazione4) & "-"
                                    End If
                                End If
                            End If
                        End If
                        Print #1, RecordGara
                        RecordGara = Null
                    End If
                    rcsRisultati.MoveNext
                    If rcsRisultati.EOF Then
                        Exit Do
                    End If
                Loop
                Print #1, ""
                 If rcsRisultati.EOF Then
                    Exit Do
                End If
            End If
        Loop
        If rcsRisultati.EOF Then
            Exit Do
        End If
    Loop
    Set QdfClSocietà = db.QueryDefs("QryClassificaSocietàTxt")
    QdfClSocietà.Parameters("Forms!ImpostaLocalitàMeeting!CercaLocalità") = Forms!ImpostaLocalitàMeeting!CercaLocalità

    Set rcsClsocietà = QdfClSocietà.OpenRecordset
    If Not rcsClsocietà.EOF Then
        Print #1, ""
        Print #1, ""
        Print #1, "--------------------------------------------------------------------------------"
        Print #1, "   ---   CLASSIFICA SOCIETA'   ---"
        Print #1, "                                    Regione     Punt.   Oro  Arg Bro Nga  Med"
        Print #1, "--------------------------------------------------------------------------------"
        Do Until rcsClsocietà.EOF
            tempfascia = rcsClsocietà!IdFascia
            Print #1, ""
                If rcsClsocietà!IdFascia > 0 Then
                Print #1, "   ---   " & rcsClsocietà!DescFascia & "   ---"
                Print #1, ""
            End If
            Do While rcsClsocietà!IdFascia = tempfascia
                RecordGara = RecordGara & " "
                lunghezza = Len(rcsClsocietà!Piazzamento)
                Differenza = 3 - lunghezza
                RecordGara = RecordGara & rcsClsocietà!Piazzamento & String(Differenza, " ") & " "
                lunghezza = Len(rcsClsocietà!Società)
                Differenza = 30 - lunghezza
                If Differenza < 0 Then
                    RecordGara = RecordGara & Left(rcsClsocietà!Società, 30) & " "
                Else
                    RecordGara = RecordGara & rcsClsocietà!Società & String(Differenza, " ") & " "
                End If
                lunghezza = Len(rcsClsocietà!Reg)
                Differenza = 10 - lunghezza
                If Differenza < 0 Then
                    RecordGara = RecordGara & Left(rcsClsocietà!Reg, 10) & " "
                Else
                    RecordGara = RecordGara & rcsClsocietà!Reg & String(Differenza, " ") & " "
                End If
                Differenza = 9 - Len(Format(rcsClsocietà!Punteggio, "#.00"))
                RecordGara = RecordGara & String(Differenza, " ") & Format(rcsClsocietà!Punteggio, "#.00") & " "
                Differenza = 3 - Len(rcsClsocietà!Oro)
                RecordGara = RecordGara & String(Differenza, " ") & Format(rcsClsocietà!Oro) & " "
                Differenza = 3 - Len(rcsClsocietà!Argento)
                RecordGara = RecordGara & String(Differenza, " ") & Format(rcsClsocietà!Argento) & " "
                Differenza = 3 - Len(rcsClsocietà!Bronzo)
                RecordGara = RecordGara & String(Differenza, " ") & Format(rcsClsocietà!Bronzo) & " "
                Differenza = 3 - Len(rcsClsocietà!GareDisputate)
                RecordGara = RecordGara & String(Differenza, " ") & Format(rcsClsocietà!GareDisputate) & " "
                Differenza = 7 - Len(Format(rcsClsocietà!Media, "#.00"))
                RecordGara = RecordGara & String(Differenza, " ") & Format(rcsClsocietà!Media, "#.00")
                Print #1, RecordGara
                RecordGara = Null
                rcsClsocietà.MoveNext
                If rcsClsocietà.EOF Then
                    Exit Do
                End If
            Loop
        Loop
    End If
    DoCmd.SetWarnings False
    CurrentDb.Execute "delete * from StatisticaTxt"
    Call Statistica
    sqlString = "SELECT * FROM ElencoQueryStatisticaTxt ORDER BY Ordine"
    Set qdefElencoQuery = db.CreateQueryDef("", sqlString)
    Set RcsEleQueryStat = qdefElencoQuery.OpenRecordset()
    Do Until RcsEleQueryStat.EOF
        DoCmd.OpenQuery (RcsEleQueryStat!nomeQuery)
        RcsEleQueryStat.MoveNext
    Loop
    Set RcsStatistica = db.OpenRecordset("StatisticaTxt")
    Print #1, ""
    Print #1, ""
    Print #1, "----------------------------------------------------------------------------"
    Print #1, "   ---   STATISTICA FINALE     ---"
    Print #1, "----------------------------------------------------------------------------"
    Print #1, ""
    Do Until RcsStatistica.EOF
        RecordGara = RecordGara & " "
        lunghezza = Len(RcsStatistica!Descrizione)
        Differenza = 50 - lunghezza
        RecordGara = RecordGara & RcsStatistica!Descrizione & String(Differenza, " ")
        If IsNull(RcsStatistica!valore) Then
            valore = 0
        Else
            valore = RcsStatistica!valore
        End If
        If InStr(1, valore, ",") > 0 Then
            lunghezza = Len(valore) - 3
        Else
            lunghezza = Len(valore)
        End If
        Differenza = 5 - lunghezza
        RecordGara = RecordGara & String(Differenza, " ") & valore
        Print #1, RecordGara
        If RcsStatistica!finegruppo Then
            Print #1, ""
        End If
        RecordGara = Null
        RcsStatistica.MoveNext
    Loop
Exit_RisultatiTxt:
    On Error Resume Next
    Forms!inizio!Parametro1 = 0
    Close #1
    DoCmd.SetWarnings True
    Exit Function
Err_Risultatitxt:
    DoCmd.Echo True
    RegistraEvento "Nuoto.RisultatiTxt", "Errore " & Err.Number & ": " & Err.Description   ' rev. 18/12/2026
    MsgBox Err.Description
    Resume Exit_RisultatiTxt
End Function
Function ClassificaStagionaleSocietàTxt(TitoloRiga1 As String, TitoloRiga2 As String)
    Dim db As Object
    Dim NomeFile As String
    Dim rcsClsocietà As Object
    Dim RecordGara
    Dim Percorso As String
    Dim lunghezza As Integer
    Dim Differenza As Integer
    Dim tempfascia As Integer

    Percorso = PercorsoDatabase
    Set db = CurrentDb()
    NomeFile = Percorso & "AppoggioFile\ClassStag_Societa.txt"
    Open NomeFile For Output As #1
    If DCount("Società", "ClassificaStagionale") > 0 Then
        Set rcsClsocietà = db.OpenRecordset("ClassificaStagionale")
        Print #1, ""
        Print #1, ""
        Print #1, ""
        Print #1, "------------------------------------------------------------------------------"
        Print #1, TitoloRiga1
        Print #1, TitoloRiga2
        Print #1, "                                     Punt.    Oro  Ar.  Br."
        Print #1, "------------------------------------------------------------------------------"
        Print #1, ""
        Do Until rcsClsocietà.EOF
            tempfascia = rcsClsocietà!IdFascia
            Print #1, ""
            Print #1, "   ---   " & rcsClsocietà!DescFascia & "   ---"
            Print #1, ""
            Do While rcsClsocietà!IdFascia = tempfascia
                RecordGara = RecordGara & " "
                lunghezza = Len(rcsClsocietà!Piazzamento)
                Differenza = 3 - lunghezza
                RecordGara = RecordGara & rcsClsocietà!Piazzamento & String(Differenza, " ") & " "
                lunghezza = Len(rcsClsocietà!Società)
                Differenza = 30 - lunghezza
                If Differenza < 0 Then
                    RecordGara = RecordGara & Left(rcsClsocietà!Società, 30) & " "
                Else
                    Differenza = 30 - lunghezza
                    RecordGara = RecordGara & rcsClsocietà!Società & String(Differenza, " ") & " "
                End If
                Differenza = 10 - Len(Format(rcsClsocietà!Punteggio, "#,##0.00"))
                RecordGara = RecordGara & String(Differenza, " ") & Format(rcsClsocietà!Punteggio, "#,##0.00") & " "
                Differenza = 4 - Len(rcsClsocietà!Oro)
                RecordGara = RecordGara & String(Differenza, " ") & Format(rcsClsocietà!Oro) & " "
                Differenza = 4 - Len(rcsClsocietà!Argento)
                RecordGara = RecordGara & String(Differenza, " ") & Format(rcsClsocietà!Argento) & " "
                Differenza = 4 - Len(rcsClsocietà!Bronzo)
                RecordGara = RecordGara & String(Differenza, " ") & Format(rcsClsocietà!Bronzo)
                Print #1, RecordGara
                RecordGara = Null
                rcsClsocietà.MoveNext
                If rcsClsocietà.EOF Then
                    Exit Do
                End If
            Loop
        Loop
    End If
Exit_RisultatiTxt:
    Close #1
    Exit Function
Error_Risultatitxt:
    DoCmd.Echo True
    RegistraEvento "Nuoto.ClassificaStagionaleSocietàTxt", "Errore " & Err.Number & ": " & Err.Description   ' rev. 18/12/2026
    MsgBox Err.Description
    Resume Exit_RisultatiTxt
End Function
Sub ClassificaIndividualetxt(TitoloRiga1 As String, TitoloRiga2 As String)
On Error GoTo Error_ClassificaIndividualetxt
    Dim db As Object
    Dim sqlTxt As String
    Dim NomeFile As String
    Dim qdfClassifica As Object
    Dim rcsClassifica As Object
    Dim RecordGara
    Dim Percorso As String
    Dim lunghezza As Integer
    Dim Differenza As Integer
    Dim CategoriaTemp As String
    Dim StringaGara As String

    sqlTxt = sqlTxt & "SELECT MiglioriPunteggi.Piazzamento, MiglioriPunteggi.CodiceAtleta, MiglioriPunteggi.Atleta, MeetingAtleti.AnnoNascita, Società.Società, MiglioriPunteggi.TotPunti, MiglioriPunteggi.Ori, MiglioriPunteggi.SL, MiglioriPunteggi.DO, MiglioriPunteggi.RA, MiglioriPunteggi.FA, MiglioriPunteggi.MI, MiglioriPunteggi.Categoria, MiglioriPunteggi.Sesso "
    sqlTxt = sqlTxt & "FROM Società INNER JOIN (((MiglioriPunteggi INNER JOIN DescCategorie ON MiglioriPunteggi.Categoria = DescCategorie.Categoria) INNER JOIN DescSesso ON MiglioriPunteggi.Sesso = DescSesso.Sesso) INNER JOIN MeetingAtleti ON MiglioriPunteggi.CodiceAtleta = MeetingAtleti.CodiceAtleta) ON Società.CodSocietà = MeetingAtleti.CodSocietà "
    sqlTxt = sqlTxt & "WHERE MiglioriPunteggi.Piazzamento <= " & [Forms]![ClassificheStagionali]![InClassifica] & " "
    sqlTxt = sqlTxt & "ORDER BY MiglioriPunteggi.Sesso, MiglioriPunteggi.Categoria, MiglioriPunteggi.Piazzamento;"

    Percorso = PercorsoDatabase
    Set db = CurrentDb()
    Set qdfClassifica = db.CreateQueryDef("", sqlTxt)
    Set rcsClassifica = qdfClassifica.OpenRecordset()
    If Not rcsClassifica.EOF Then
        NomeFile = Percorso & "AppoggioFile\ClassStag_Individuali.txt"
        Open NomeFile For Output As #1
        Print #1, ""
        Print #1, ""
        Print #1, ""
        Print #1, "---------------------------------------------------------------------------------------------"
        Print #1, TitoloRiga1
        Print #1, TitoloRiga2
        Print #1, "                                                          Punt    ORI  SL   DO   RA   FA   MI"
        Print #1, "---------------------------------------------------------------------------------------------"
        Print #1, ""
        Do Until rcsClassifica.EOF
            CategoriaTemp = rcsClassifica!Categoria
            Do While CategoriaTemp = rcsClassifica!Categoria
                lunghezza = Len(rcsClassifica!Piazzamento)
                Differenza = 2 - lunghezza
                RecordGara = RecordGara & rcsClassifica!Piazzamento & String(Differenza, " ") & " "
                lunghezza = Len(Left(rcsClassifica!Atleta, 22))
                Differenza = 22 - lunghezza
                RecordGara = RecordGara & Left(rcsClassifica!Atleta, 22) & String(Differenza, " ") & " "
                RecordGara = RecordGara & rcsClassifica!Categoria & " "
                RecordGara = RecordGara & rcsClassifica!Sesso & " "
                lunghezza = Len(Left(rcsClassifica!Società, 25))
                Differenza = 25 - lunghezza
                RecordGara = RecordGara & Left(rcsClassifica!Società, 25) & String(Differenza, " ") & " "
                Differenza = 8 - Len(Format(rcsClassifica!TotPunti, "#,##0,00"))
                RecordGara = RecordGara & String(Differenza, " ") & Format(rcsClassifica!TotPunti, "#,##0,00") & " "
                Differenza = 2 - Len(rcsClassifica!Ori)
                RecordGara = RecordGara & String(Differenza, " ") & Format(rcsClassifica!Ori) & " "
                Differenza = 4 - Len(rcsClassifica!SL)
                RecordGara = RecordGara & String(Differenza, " ") & Format(rcsClassifica!SL) & " "
                Differenza = 4 - Len(rcsClassifica!Do)
                RecordGara = RecordGara & String(Differenza, " ") & Format(rcsClassifica!Do) & " "
                Differenza = 4 - Len(rcsClassifica!RA)
                RecordGara = RecordGara & String(Differenza, " ") & Format(rcsClassifica!RA) & " "
                Differenza = 4 - Len(rcsClassifica!FA)
                RecordGara = RecordGara & String(Differenza, " ") & Format(rcsClassifica!FA) & " "
                Differenza = 4 - Len(rcsClassifica!MI)
                RecordGara = RecordGara & String(Differenza, " ") & Format(rcsClassifica!MI) & " "
                Print #1, RecordGara
                RecordGara = Null
                rcsClassifica.MoveNext
                 If rcsClassifica.EOF Then
                    Exit Do
                End If
            Loop
        Print #1, ""
        Loop
    End If
Exit_ClassificaIndividualeTxt:
    Close #1
    Exit Sub
Error_ClassificaIndividualetxt:
    DoCmd.Echo True
    RegistraEvento "Nuoto.ClassificaIndividualetxt", "Errore " & Err.Number & ": " & Err.Description   ' rev. 18/12/2026
    MsgBox Err.Description
    Resume Exit_ClassificaIndividualeTxt
End Sub
Function MiglioriTempi()
    Dim IntContatore As Integer

    DoCmd.Hourglass True
    CurrentDb.Execute "Delete * From MiglioriTempi"
    For IntContatore = 1 To 5
        DoCmd.OpenQuery "QryAccodaMiglioritempi_Filtro"
        DoCmd.OpenQuery "QryAccodaMiglioritempi"
        CurrentDb.Execute "Delete * From MiglioriTempi_Filtro"
    Next IntContatore
    DoCmd.OpenQuery "QryAnnullaMiglioriTempiNuotoTot"
    DoCmd.OpenQuery "AggIdTempoMigliore"
    DoCmd.Hourglass False
End Function
Function VisUnioneCodiciAtleti()
    On Error Resume Next
    Dim Scheda1 As Form
    Set Scheda1 = Screen.ActiveForm
    If Err > 0 Or Scheda1.Name = "Inizio" Then
        DoCmd.OpenForm "UnioneCodiciAtleti"
    Else
        If Scheda1.tag <> "ChiudiNo" Then
            DoCmd.OpenForm "UnioneCodiciAtleti", , , , , , Scheda1.Name
            Scheda1.Visible = False
        Else
            DoCmd.OpenForm "UnioneCodiciAtleti"
        End If
    End If
End Function
Function VisAtletiDoppi()
    On Error Resume Next
    Dim Scheda1 As Form
    Set Scheda1 = Screen.ActiveForm
    If Err > 0 Or Scheda1.Name = "Inizio" Then
        DoCmd.OpenForm "AtletiDoppi", acFormDS
    Else
        Scheda1.Visible = False
        DoCmd.OpenForm "AtletiDoppi", acFormDS, , , , , Scheda1.Name
        Scheda1.Visible = False
    End If
End Function
Function ClassificaProgrammaGare(Ordinamento As String, Optional GruppoSesso As Integer = 1, Optional GruppoCategoria As Integer = 1)
    Dim sqlTxt As String
    Dim OrdinamentoST As String
    Dim OrdineCategoriaSesso As String
    Dim OrdineSesso As String
    Dim Batteria As String

    If Ordinamento = "Alfa" Then
    On Error Resume Next
        If GruppoSesso = 1 Then
            If Err = 0 Then
                OrdineCategoriaSesso = "MeetingAtleti.Sesso,"
            End If
        End If
        If GruppoCategoria = 1 Then
            If Err = 0 Then
                OrdineCategoriaSesso = OrdineCategoriaSesso & "Categorie.TipoAtleta, Categorie.ClassificaPerAnno, "
            End If
        End If
    On Error GoTo 0
        sqlTxt = "SELECT GareLocalità.IdgaraLocalità, MeetingIscrizioni.OrdineTempoIscrizione"
        sqlTxt = sqlTxt & " FROM Distanze INNER JOIN (GareLocalità INNER JOIN ((MeetingIscrizioni INNER JOIN MeetingAtleti ON MeetingIscrizioni.CodiceAtleta = MeetingAtleti.CodiceAtleta) INNER JOIN Categorie ON (Categorie.Sesso = MeetingAtleti.Sesso) AND (Categorie.TipoAtleta = MeetingAtleti.TipoAtleta) AND (MeetingAtleti.AnnoNascita = Categorie.AnnoNascita)) ON GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità) ON Distanze.IdGara = GareLocalità.IdGara"
        sqlTxt = sqlTxt & " WHERE GareLocalità.IdLocalità = " & Forms!ImpostaLocalitàMeeting!CercaLocalità
        sqlTxt = sqlTxt & " ORDER BY  GareLocalità.Turno, GareLocalità.IdGaraLocalità, " & OrdineCategoriaSesso & "IIf([Min] = 0 And [Sec] = 0, 0, 1), MeetingIscrizioni.TempoIscrizione DESC, MeetingAtleti.Atleta;"
        Call ElaboraProgrammaGare(sqlTxt)
    Else
        If Ordinamento = "" Then
            OrdinamentoST = "Desc"
        End If
        sqlTxt = "SELECT GareLocalità.IdgaraLocalità, MeetingIscrizioni.TempoIscrizione, MeetingIscrizioni.OrdineTempoIscrizione, GareLocalità.Turno"
        'SqlTxt = SqlTxt & " FROM Distanze INNER JOIN (GareLocalità INNER JOIN ((MeetingIscrizioni INNER JOIN MeetingAtleti ON MeetingIscrizioni.CodiceAtleta = MeetingAtleti.CodiceAtleta) INNER JOIN Categorie ON (MeetingAtleti.AnnoNascita = Categorie.AnnoNascita) AND (Categorie.TipoAtleta = MeetingAtleti.TipoAtleta) AND (Categorie.Sesso = MeetingAtleti.Sesso)) ON GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità) ON Distanze.IdGara = GareLocalità.IdGara"
        sqlTxt = sqlTxt & "  FROM (Distanze INNER JOIN (GareLocalità INNER JOIN ((MeetingIscrizioni INNER JOIN MeetingAtleti ON MeetingIscrizioni.CodiceAtleta = MeetingAtleti.CodiceAtleta) INNER JOIN Categorie ON (MeetingAtleti.Sesso = Categorie.Sesso) AND (MeetingAtleti.TipoAtleta = Categorie.TipoAtleta) AND (MeetingAtleti.AnnoNascita = Categorie.AnnoNascita)) ON GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità) ON Distanze.IdGara = GareLocalità.IdGara) INNER JOIN StampaProgramma ON GareLocalità.IdGaraLocalità = StampaProgramma.IdGaraLocalità"
        sqlTxt = sqlTxt & " WHERE GareLocalità.IdLocalità = " & Forms!ImpostaLocalitàMeeting!CercaLocalità & " and Distanze.Decrescente = -1 AND MeetingIscrizioni.GaraAssente=False AND MeetingIscrizioni.AssenzaOnLine=False"
        'SqlTxt = SqlTxt & " WHERE GareLocalità.IdLocalità = " & Forms!ImpostaLocalitàMeeting!CercaLocalità & " and Distanze.Decrescente = -1 and GareLocalità.livello <> ""f"""
        sqlTxt = sqlTxt & " ORDER BY GareLocalità.Turno, GareLocalità.IdgaraLocalità, IIf([min]=0 And [sec]=0,0,1) " & OrdinamentoST & " , MeetingIscrizioni.TempoIscrizione " & Ordinamento & ", Categorie.AnnoNascita, MeetingAtleti.Atleta;"
        Call ElaboraProgrammaGare(sqlTxt)

        sqlTxt = "SELECT GareLocalità.IdgaraLocalità, MeetingIscrizioni.TempoIscrizione, MeetingIscrizioni.OrdineTempoIscrizione, GareLocalità.Turno"
        'SqlTxt = SqlTxt & " FROM Distanze INNER JOIN (GareLocalità INNER JOIN ((MeetingIscrizioni INNER JOIN MeetingAtleti ON MeetingIscrizioni.CodiceAtleta = MeetingAtleti.CodiceAtleta) INNER JOIN Categorie ON (MeetingAtleti.AnnoNascita = Categorie.AnnoNascita) AND (Categorie.TipoAtleta = MeetingAtleti.TipoAtleta) AND (Categorie.Sesso = MeetingAtleti.Sesso)) ON GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità) ON Distanze.IdGara = GareLocalità.IdGara"
        sqlTxt = sqlTxt & "  FROM (Distanze INNER JOIN (GareLocalità INNER JOIN ((MeetingIscrizioni INNER JOIN MeetingAtleti ON MeetingIscrizioni.CodiceAtleta = MeetingAtleti.CodiceAtleta) INNER JOIN Categorie ON (MeetingAtleti.Sesso = Categorie.Sesso) AND (MeetingAtleti.TipoAtleta = Categorie.TipoAtleta) AND (MeetingAtleti.AnnoNascita = Categorie.AnnoNascita)) ON GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità) ON Distanze.IdGara = GareLocalità.IdGara) INNER JOIN StampaProgramma ON GareLocalità.IdGaraLocalità = StampaProgramma.IdGaraLocalità"
        sqlTxt = sqlTxt & " WHERE GareLocalità.IdLocalità = " & Forms!ImpostaLocalitàMeeting!CercaLocalità & " and Distanze.Decrescente = 0 AND MeetingIscrizioni.GaraAssente=False AND MeetingIscrizioni.AssenzaOnLine=False"
        'SqlTxt = SqlTxt & " WHERE GareLocalità.IdLocalità = " & Forms!ImpostaLocalitàMeeting!CercaLocalità & " and Distanze.Decrescente = 0 and GareLocalità.livello <> ""f"""
        sqlTxt = sqlTxt & " ORDER BY GareLocalità.Turno, GareLocalità.IdgaraLocalità, IIf([min]=0 And [sec]=0,0,1) Desc, MeetingIscrizioni.TempoIscrizione, MeetingIscrizioni.TempoIscrizione " & Ordinamento & ", Categorie.AnnoNascita DESC , MeetingAtleti.Atleta;"
        Call ElaboraProgrammaGare(sqlTxt)

        'SqlTxt = "SELECT GareLocalità.IdgaraLocalità, MeetingIscrizioni.TempoIscrizione, MeetingIscrizioni.OrdineTempoIscrizione, GareLocalità.Turno"
        'SqlTxt = SqlTxt & "  FROM (Distanze INNER JOIN (GareLocalità INNER JOIN ((MeetingIscrizioni INNER JOIN MeetingAtleti ON MeetingIscrizioni.CodiceAtleta = MeetingAtleti.CodiceAtleta) INNER JOIN Categorie ON (MeetingAtleti.Sesso = Categorie.Sesso) AND (MeetingAtleti.TipoAtleta = Categorie.TipoAtleta) AND (MeetingAtleti.AnnoNascita = Categorie.AnnoNascita)) ON GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità) ON Distanze.IdGara = GareLocalità.IdGara) INNER JOIN StampaProgramma ON GareLocalità.IdGaraLocalità = StampaProgramma.IdGaraLocalità"
        'SqlTxt = SqlTxt & " WHERE GareLocalità.IdLocalità = " & Forms!ImpostaLocalitàMeeting!CercaLocalità & " and Distanze.Decrescente = -1 and GareLocalità.livello = ""f"""
        'SqlTxt = SqlTxt & " ORDER BY GareLocalità.Turno, GareLocalità.IdGaraLocalità, Categorie.TipoAtleta DESC , Categorie.ClassificaPerAnno, MeetingIscrizioni.TempoIscrizione DESC , Categorie.AnnoNascita, MeetingAtleti.Atleta;"
        'Call ElaboraProgrammaGare(SqlTxt)

    End If
End Function
Sub ElaboraProgrammaGare(sqlTxt As String)
    Dim db As Object
    Dim QdfProgramma As Object
    Dim RcsProgramma As Object
    Dim IdGaraLocalitàTemp As Long
    Dim turnoTemp As Integer
    Dim i As Integer

    Set db = CurrentDb()
    Set QdfProgramma = db.CreateQueryDef("", sqlTxt)
    Set RcsProgramma = QdfProgramma.OpenRecordset()
    Do Until RcsProgramma.EOF
        IdGaraLocalitàTemp = RcsProgramma!IdGaraLocalità
        i = 1
        Do While IdGaraLocalitàTemp = RcsProgramma!IdGaraLocalità
            RcsProgramma.Edit
            RcsProgramma!OrdineTempoIscrizione = i
            RcsProgramma.Update
            i = i + 1
            RcsProgramma.MoveNext
            If RcsProgramma.EOF Then
                Exit Do
            End If
        Loop
        If RcsProgramma.EOF Then
            Exit Do
        End If
    Loop
    Call OrdinamentoProgrammaStaffette   'ordinamento staffette
End Sub
Function EsportaProgrammaInExcel()
    Dim risposta As Integer
    Dim NomeFile As String
    Dim Percorso As String
    If Forms!ImpostaLocalitàMeeting!OrdinamentoTempi = 1 Then
        risposta = ClassificaProgrammaGare("Desc")
    ElseIf Forms!ImpostaLocalitàMeeting!OrdinamentoTempi = 2 Then
        risposta = ClassificaProgrammaGare("")
    Else
        risposta = ClassificaProgrammaGare("Alfa")
    End If
    Percorso = PercorsoDatabase & "AppoggioFile\"
    NomeFile = Replace(Forms!LocalitàDati!Località, ".", "")
    NomeFile = Replace(NomeFile, "'", "")
    NomeFile = Replace(NomeFile, " ", "")
    NomeFile = Replace(NomeFile, """", "")
    NomeFile = Replace(NomeFile, "/", "-")
    NomeFile = Replace(NomeFile, "\", "-")
    NomeFile = Percorso & Format(NomeFile, ">") & "_Prg.xls"
    DoCmd.TransferSpreadsheet acExport, acSpreadsheetTypeExcel9, "QryEspIscrizioniXls", NomeFile
    MsgBox "Attenzione!!!. Il del programma gare formato xls è stato salvato all'interno della seguente percorso" & PercorsoDatabase & "AppoggioFile\...", vbInformation + vbOKOnly, "Percorso di salvataggio"
End Function
Function TrasferisciDatiSuStorico()
    On Error Resume Next
    Dim Scheda1 As Form
    Set Scheda1 = Screen.ActiveForm
    If Err > 0 Then
        DoCmd.OpenForm "TrasferisciDatiSuStorico"
    Else
        DoCmd.OpenForm "TrasferisciDatiSuStorico", , , , , , Scheda1.Name
        Scheda1.Visible = False
    End If
End Function
Sub AggSrptClassificaIndividuale()
    Dim NomeReport As String
    Dim RcsColonne As Object
    Dim RcsPunteggiGara As Object
    Dim QdfPunteggiGara As Object
    Dim nomeCampo As Variant
    Dim i As Integer
    Dim NumCampi As Integer
    Dim SRptClassifica As Report

    i = 0
    CurrentDb.Execute "Delete * From ColonnePunteggiGara"
    DoCmd.DeleteObject acTable, "MiglioriPunteggiGara"
    DoCmd.OpenQuery ("QcmdCreaMiglioriPuntiGara")
    'Set QdfPunteggiGara = CurrentDb.QueryDefs("QryMiglioriPuntiPerGara")
    'If InStr(QdfPunteggiGara.SQL, " In ") > 0 Then
        'QdfBilancio.SQL = Left(QdfBilancio.SQL, InStr(QdfBilancio.SQL, " In ") - 1) & ";"
    'End If
    'QdfPunteggiGara.Parameters("[Forms]![ClassificheStagionali]![Stagione]") = Forms!ClassificheStagionali!Stagione
    'QdfPunteggiGara.Parameters("[Forms]![ClassificheStagionali]![TipoCampionato]") = [Forms]![ClassificheStagionali]![TipoCampionato]
    Set RcsPunteggiGara = CurrentDb.OpenRecordset("MiglioriPunteggiGara")
    'Set RcsPunteggiGara = QdfPunteggiGara.OpenRecordset()
    Set RcsColonne = CurrentDb.OpenRecordset("ColonnePunteggiGara")
    NumCampi = RcsPunteggiGara.Fields.Count
    For i = 2 To NumCampi - 1
        'strTemp = strTemp & "'" & RcsBilancio.Fields(I).Name & "'"
        'If I < NumCampi - 1 Then
            'strTemp = strTemp & ","
        'End If
        RcsColonne.AddNew
        RcsColonne!NomeColonna = RcsPunteggiGara.Fields(i).Name
        RcsColonne.Update
    Next i
    RcsPunteggiGara.Close
    'Set QdfBilancio = CurrentDb.QueryDefs("QryBilancioX")
    'QdfBilancio.SQL = Left(QdfBilancio.SQL, Len(QdfBilancio.SQL) - 1) & " In (" & strTemp & ");"
    'QdfBilancio.Close
    NomeReport = "SRptClassificaIndividuale"
    DoCmd.OpenReport NomeReport, acViewDesign
    Set SRptClassifica = Reports!SrptClassificaindividuale

    i = 0
    RcsColonne.MoveFirst
    Do Until RcsColonne.EOF
        i = i + 1
        SRptClassifica("Colonna" & i).Caption = RcsColonne!NomeColonna
        SRptClassifica("Campo" & i).ControlSource = RcsColonne!NomeColonna
        RcsColonne.MoveNext
    Loop
    RcsColonne.Close
    Set SRptClassifica = Nothing
    DoCmd.Close acReport, "SRptClassificaIndividuale", acSaveYes
End Sub
Function VisClassificaIndividuale()
    On Error Resume Next
    Dim Scheda1 As Form
    Set Scheda1 = Screen.ActiveForm
    If Err > 0 Or Scheda1.Name = "Inizio" Then
        DoCmd.OpenForm "ClassificheStagionali"
    Else
        DoCmd.OpenForm "ClassificheStagionali", , , , , , Scheda1.Name
        Scheda1.Visible = False
    End If
End Function
Function z_ClassificaStagionaleSocietà()
    Dim db As Object
    Dim qdfClassifica As Object
    Dim rcsClassifica As Object
    Dim i As Integer
    Dim x As Integer
    Dim Temp As Integer
    Dim risposta As Integer
    DoCmd.SetWarnings False
    CurrentDb.Execute "DELETE * FROM ClassificaStagionale"
    Set db = CurrentDb()
    Set qdfClassifica = db.QueryDefs("QCmdClassificaStagionale")
    qdfClassifica.Parameters("CampionatoImp") = Forms!ClassificaStagionale!TipoCampionato
    qdfClassifica.Execute
    Set rcsClassifica = db.OpenRecordset("ClassificaStagionale")
    If Not rcsClassifica.EOF Then
        i = 1
        x = i
        Temp = rcsClassifica!Punteggio
        rcsClassifica.Edit
        rcsClassifica!Piazzamento = i
        rcsClassifica.Update
        rcsClassifica.MoveNext
        Do Until rcsClassifica.EOF
            i = i + 1
            If rcsClassifica!Punteggio < Temp Then
                x = i
                Temp = rcsClassifica!Punteggio
                rcsClassifica.Edit
                rcsClassifica!Piazzamento = i
                rcsClassifica.Update
            Else
                rcsClassifica.Edit
                rcsClassifica!Piazzamento = x
                rcsClassifica.Update
            End If
            rcsClassifica.MoveNext
        Loop
        rcsClassifica.Close
        qdfClassifica.Close
        Dim DocName As String
        DocName = "ClassificaStagionale"
        DoCmd.OpenReport DocName, A_PREVIEW
    Else
        Beep
        risposta = MsgBox("Attenzione classifica stagionale non stampabile.@Premere 'OK' per proseguire.", vbOKOnly, "Classifca non stampabile")
    End If
    DoCmd.SetWarnings True
End Function
Function elencoatleti()
    On Error Resume Next
    Dim Scheda1 As Form
    Set Scheda1 = Screen.ActiveForm
    If Err > 0 Then
        DoCmd.OpenForm "ElencoAtleti"
    Else
        DoCmd.OpenForm "elencoAtleti", , , , , , Scheda1.Name
        Scheda1.Visible = False
    End If
End Function
Function StampaRicevute()
    On Error Resume Next
    Dim Scheda1 As Form
    Set Scheda1 = Screen.ActiveForm
    If Err > 0 Then
        DoCmd.OpenForm "Ricevute"
    Else
        DoCmd.OpenForm "Ricevute", , , , , , Scheda1.Name
        Scheda1.Visible = False
    End If
End Function
Sub AggRicevute()
    CurrentDb.Execute "DELETE * FROM Ricevute WHERE Ricevute.Pagato=No AND Ricevute.numero=0 AND Ricevute.Idlocalità=" & Forms!ImpostaLocalitàMeeting!CercaLocalità
    CurrentDb.Execute "DELETE * FROM Ricevute WHERE Ricevute.Numero=0 AND Ricevute.Idlocalità=" & Forms!ImpostaLocalitàMeeting!CercaLocalità
    '---------originale
    'CurrentDb.Execute "DELETE * FROM Ricevute WHERE Ricevute.Pagato = No and not staffetta and IdLocalità = " & Forms!ImpostaLocalitàMeeting!CercaLocalità
    '---------originale
    CurrentDb.Execute "Delete * from RisultatiGen"
    CurrentDb.Execute "Delete * from RicevuteT1"
    CurrentDb.Execute "Delete * from RicevuteT2"
    DoCmd.OpenQuery "QCmdRisultatiGen"
    If Forms!LocalitàDati!QuoteIscrizioniFisse Then
        DoCmd.OpenQuery "QCmdCreaRicevuteTipo1"
        DoCmd.OpenQuery "QCmdRicevuteTipo1"
        DoCmd.OpenQuery "QCmdAggRicevuteTipo1"
        'DoCmd.OpenQuery "cmdAggRicevuteOrganizzazione"
    Else
        'DoCmd.OpenQuery "QCmdCreaRicevuteTipo2"
        DoCmd.OpenQuery "QCmdAccodaRicevuteTipo2"
        DoCmd.OpenQuery "QCmdRicevuteTipo2"
        DoCmd.OpenQuery "QCmdAggRicevuteTipo2"
        DoCmd.OpenQuery "QCmdCancRicevuteTipo2"
        DoCmd.OpenQuery "cmdAggRicevuteOrganizzazione"
    End If
    DoCmd.OpenQuery "cmdAggRicevuteDescLocalita"
    Call ProgressivoRicevute
    CurrentDb.Execute "Delete * from RisultatiGen"
    CurrentDb.Execute "Delete * from RicevuteT1"
    CurrentDb.Execute "Delete * from RicevuteT2"
End Sub
Sub ChiudiMaschera(NomeMaschera, MascheraInChiusura As String)
    Dim i As Integer
    If Not IsNull(NomeMaschera) And NomeMaschera <> "" Then
        If SysCmd(acSysCmdGetObjectState, acForm, NomeMaschera) > 0 Then
            If Forms(NomeMaschera).DefaultView = 2 Then
                DoCmd.OpenForm (NomeMaschera), acFormDS
            Else
                DoCmd.OpenForm (NomeMaschera)
            End If
        End If
    Else
        For i = 1 To Forms.Count - 1
            If Forms(i).Visible And Forms(i).Name <> MascheraInChiusura Then
                Exit Sub
            End If
        Next i
        DoCmd.OpenForm "Inizio"
    End If
End Sub
Function StampaQuoteIscrizionePerGara()
    DoCmd.SetWarnings False
    Call AggRicevute
    DoCmd.SetWarnings True
    DoCmd.OpenReport "SocietàQuoteIscrizioniPerGara", A_PREVIEW
End Function
Sub AggiornaSenzaCodice(IdProvvisorio)
On Error GoTo Error_AggiornaSenzaCodice
    Dim sqlTxt As String
    DoCmd.OpenQuery "cmdAggSenzaCodice"
exit_AggiornaSenzaCodice:
    Exit Sub
Error_AggiornaSenzaCodice:
    GestisciErrore "AggiornaSenzaCodice"   ' revisione: messaggio + registro + ripristino avvisi (era: MsgBox Err.Description)
    Resume exit_AggiornaSenzaCodice
End Sub
Function VisStoricoGare()
    On Error Resume Next
    Dim Scheda1 As Form
    Set Scheda1 = Screen.ActiveForm
    If Err > 0 Then
        DoCmd.OpenForm "SelezioneStorico"
    Else
        DoCmd.OpenForm "SelezioneStorico", , , , , , Scheda1.Name
        Scheda1.Visible = False
    End If
End Function
Function VisCategorie()
    On Error Resume Next
    Dim Scheda1 As Form
    Set Scheda1 = Screen.ActiveForm
    If Err > 0 Then
        DoCmd.OpenForm "Categorie", acFormDS
    Else
        Scheda1.Visible = False
        DoCmd.OpenForm "Categorie", acFormDS, , , , , Scheda1.Name
    End If
End Function
Sub Statistica()
    DoCmd.OpenQuery "MeetingConteggioAtletiFemmineTot"
    DoCmd.OpenQuery "MeetingConteggioAtletiMaschiTot"
    DoCmd.OpenQuery "CompilaIscrittiDonnePergara"
    DoCmd.OpenQuery "CompilaIscrittiUominiPergara"
    DoCmd.OpenQuery "CompilaPresentiDonnePergara"
    DoCmd.OpenQuery "CompilaPresentiDonnePerSocietà"
    DoCmd.OpenQuery "CompilaPresentiUominiPergara"
    DoCmd.OpenQuery "CompilaPresentiUominiPerSocietà"
    DoCmd.OpenQuery "CompilaRitiriDonne"
    DoCmd.OpenQuery "CompilaSqualificheDonne"
    DoCmd.OpenQuery "CompilaRitiriUomini"
    DoCmd.OpenQuery "CompilaSqualificheUomini"
    DoCmd.OpenQuery "CompilaSqualificheStaffette"
    DoCmd.OpenQuery "CompilaStaffettePresenti"
    DoCmd.OpenQuery "CompilaStaffetteIscritte"
End Sub
Public Sub CorreggiTempoGara()
    DoCmd.SetWarnings False
    DoCmd.OpenQuery "QcmdAggBattMareRitardo"
    DoCmd.OpenQuery "QcmdCorreggiTempiGara1"
    DoCmd.OpenQuery "QcmdCorreggiTempiGara2"
End Sub
Function VisStampaRisultati()
    On Error Resume Next
    Dim Scheda1 As Form
    Set Scheda1 = Screen.ActiveForm
    If Err > 0 Then
        DoCmd.OpenForm "StampaRisultati"
    Else
        Scheda1.Visible = False
        DoCmd.OpenForm "StampaRisultati", , , , , , Scheda1.Name
    End If
End Function
Function AbilitaShift()
On Error GoTo Err_AbilitaShift
    Dim db As Object
    Dim prop As Object
    Const conPropNotFound = 3270

    Set db = CurrentDb()
    db.Properties("AllowByPassKey") = True
Exit_AbilitaShift:
    Exit Function
Err_AbilitaShift:
    If Err = conPropNotFound Then
        Set prop = db.CreateProperty("AllowByPassKey", dbBoolean, True)
        db.Properties.Append prop
        Resume Next
    Else
        Beep
        RegistraEvento "Nuoto.AbilitaShift", "Errore " & Err.Number & ": " & Err.Description   ' rev. 18/12/2026
        MsgBox Err.Description & " - Funzione disabilitazione tasto SHIFT non terminata correttamente", vbCritical, "Funzione non terminata"
        Resume Exit_AbilitaShift
    End If
End Function
Function DisabilitaShift()
On Error GoTo Err_DisabilitaShift
    Dim db As Object
    Dim prop As Object
    Const conPropNotFound = 3270

    Set db = CurrentDb()
    db.Properties("AllowByPassKey") = False
Exit_DisabilitaShift:
    Exit Function
Err_DisabilitaShift:
    If Err = conPropNotFound Then
        Set prop = db.CreateProperty("AllowByPassKey", dbBoolean, False)
        db.Properties.Append prop
        Resume Next
    Else
        Beep
        RegistraEvento "Nuoto.DisabilitaShift", "Errore " & Err.Number & ": " & Err.Description   ' rev. 18/12/2026
        MsgBox Err.Description & " - Funzione disabilitazione tasto SHIFT non terminata correttamente", vbCritical, "Funzione non terminata"
        Resume Exit_DisabilitaShift
    End If
End Function
Function ImportaIscrizionixls()
On Error GoTo err_ImportaIscrizioniXls
    Dim rcsIscrizionixls As Object
    Set rcsIscrizionixls = CreateObject("ADODB.Recordset")   ' late binding (era: As New ADODB.Recordset)
    Dim rcsElencoCampi As Object
    Dim rcsIscrizioni As Object
    Dim IndiceCampo As Variant
    Dim IndiceInizio As Integer
    Dim riga As String
    Dim CodiceAtleta As String
    Dim Atleta As String
    Dim Cognome As String
    Dim Nome As String
    Dim Sesso As String
    Dim anno As String
    Dim Gara As String
    Dim Tempo As String
    Dim TipoFile As Integer
    Dim strIndice As String
    Dim ContatoreIscrizioni As Integer
    Dim risposta As Integer
    Dim InizioImportazione As Integer
    Dim ValoreCampo As String
    Dim i As Integer
    Dim CampiGara(6) As String
    Dim CampiTempo(6) As String
    Dim ContaGare As Integer
    Dim ContaTempo As Integer
    Dim RigaVuota As Integer
    Dim DataNascita As String
    Dim TipoAtleta As String
    Dim Staffetta As Boolean
    Dim anomalia As Boolean
    Dim Societa As String
    Dim CodFiscale As String
    Dim Categoria As String
    Dim CodFiscaleSocieta As String

    Const PrimoCampo As String = "CodiceAtleta"
    Const PrimoCampo2 As String = "(*)"
    Const TestCampo1TipoFile3 As String = "gara1"
    Const TestCampo2TipoFile3 As String = "tempo1"
    Const separatore As String = ";"
    Const TestCampo1TipoFile2 As String = "gara"
    Const TestCampo2TipoFile2 As String = "tempo"
    Const TestCampo1TipoFile4 As String = "Luogo"
    Const TestCampo2TipoFile4 As String = "Data"
    Const sqlAccodaNomi1 As String = "INSERT INTO ImportIscrizioniNomiCampo (NomeCampo) SELECT Distanze.IdGara FROM Distanze"
    Const sqlAccodaNomi2 As String = "INSERT INTO ImportIscrizioniNomiCampo (NomeCampo) SELECT ImportIscrizioniNomiCampoFissi.NomeCampo FROM ImportIscrizioniNomiCampoFissi"
    Const sqlVerificaCampo As String = "SELECT ImportIscrizioniNomiCampo.NomeCampo FROM ImportIscrizioniNomiCampo WHERE ImportIscrizioniNomiCampo.NomeCampo="
    ImportaIscrizionixls = 2
    If Forms!Importaiscrizioni!ImportaAgonisti = True Then
        TipoAtleta = "A"
    Else
        TipoAtleta = "M"
    End If
    Staffetta = False
    anomalia = False

    CurrentProject.Connection.Execute sqlAccodaNomi1
    CurrentProject.Connection.Execute sqlAccodaNomi2

    rcsIscrizionixls.Open "ImportIscrizioniXls", CurrentProject.Connection, adOpenKeyset, adLockOptimistic
    Do Until rcsIscrizionixls.EOF
        riga = ""
        For Each IndiceCampo In rcsIscrizionixls.Fields
            If Not (IndiceCampo = "" Or IsNull(IndiceCampo)) Then
                riga = riga & IndiceCampo & separatore & IndiceCampo.Name & separatore
            End If
        Next IndiceCampo
        riga = Replace(riga, " ", "")
        riga = Replace(riga, ".", "")
        If InStr(1, riga, PrimoCampo, vbTextCompare) > 0 Or InStr(1, riga, TestCampo1TipoFile3, vbTextCompare) > 0 Or InStr(1, riga, TestCampo1TipoFile4, vbTextCompare) > 0 Then
            riga = Left(riga, Len(riga) - 1)
            If InStr(1, riga, TestCampo1TipoFile3, vbTextCompare) > 0 Then
                TipoFile = 3
                riga = Replace(riga, PrimoCampo2, "ZZ")
            ElseIf InStr(1, riga, TestCampo1TipoFile4, vbTextCompare) > 0 And InStr(1, riga, TestCampo2TipoFile4, vbTextCompare) > 0 Then
                TipoFile = 4
            ElseIf InStr(1, riga, TestCampo1TipoFile2, vbTextCompare) > 0 And InStr(1, riga, TestCampo2TipoFile2, vbTextCompare) > 0 Then
                TipoFile = 2
            Else
                TipoFile = 1
                risposta = VerificaTestataIscrizioniXls(riga) 'verifico la correttezza dell'intestazione
                If Not risposta Then
                    ImportaIscrizionixls = 2
                    GoTo exit_ImportaIscrizioniXls
                End If
            End If
            Call ControlloCampi(riga, separatore)
            rcsIscrizionixls.MoveNext
            Do Until rcsIscrizionixls.EOF
                Set rcsElencoCampi = CreateObject("ADODB.Recordset")
                rcsElencoCampi.Open "qryImportIscrizioniRigaCampi", CurrentProject.Connection
                ContaTempo = 0
                ContaGare = 0
                Do Until rcsElencoCampi.EOF
                    strIndice = rcsElencoCampi!indice
                    If IsNull(rcsIscrizionixls(strIndice)) Then
                        ValoreCampo = ""
                    Else
                        ValoreCampo = Trim(rcsIscrizionixls(strIndice))
                    End If
                    On Error Resume Next
                    Select Case Trim(rcsElencoCampi!nomeCampo)
                        Case "Categoria"
                            Categoria = delSpazi(ValoreCampo)
                            Categoria = StrConv(Categoria, vbUpperCase)
                        Case "CodiceAtleta", "TessFin", "TessUisp"
                            If Forms!inizio!Comitato = "Fin" Then
                                CodiceAtleta = Replace(ValoreCampo, " ", "")
                                CodiceAtleta = Replace(CodiceAtleta, "-", "")
                                CodiceAtleta = Replace(CodiceAtleta, "_", "")
                                If Not IsNumeric(Right(CodiceAtleta, 1)) Then CodiceAtleta = ""
                            Else
                                CodiceAtleta = ""
                            End If
                        Case "Cognome"
                            Cognome = delSpazi(ValoreCampo)
                            Cognome = StrConv(Cognome, vbUpperCase)
                        Case "Nome"
                            Nome = delSpazi(ValoreCampo)
                            Nome = StrConv(Nome, vbUpperCase)
                        Case "Atleta"
                            Atleta = delSpazi(ValoreCampo)
                            Atleta = StrConv(Atleta, vbProperCase)
                        Case "Sesso"
                            Sesso = Trim(ValoreCampo)
                            If Sesso = "X" Then Sesso = "Z"
                            If IsNumeric(Sesso) Then Sesso = ""
                        Case "Anno"
                            If ValoreCampo = "" And ((Len(Cognome & Nome) > 0 Or Len(Atleta) > 0)) Then
                                anomalia = True
                            ElseIf ValoreCampo = "" And Categoria <> "" Then
                                ValoreCampo = Categoria
                            End If
                            If ValoreCampo <> "" And Not IsNumeric(Left(ValoreCampo, 1)) Then
                            'If ValoreCampo <> "" Then
                                'If Not IsNumeric(Left(ValoreCampo, 1)) Then
                                If Forms!Importaiscrizioni!ImportaAgonisti = True Then
                                    Select Case ValoreCampo
                                        Case "jun", "juniores", "j"
                                            Atleta = "J"
                                        Case "Rag", "Ragazzi", "R"
                                            Atleta = "R"
                                        Case "K", "Cadetti", "Cad", "Ass", "Assoluti", "A", "U", "S"
                                            Atleta = "S"
                                        Case Else
                                            Atleta = "XX"
                                    End Select
                                Else
                                    Select Case ValoreCampo
                                        Case "A", "B", "C", "D", "E", "F", "G"
                                            Atleta = ValoreCampo
                                        Case "U", "U20", "U 20"
                                            Atleta = "U20"
                                        Case "U17", "U 17"
                                            Atleta = "U17"
                                        Case Else
                                            Atleta = "XX"
                                    End Select
                                End If
                                Cognome = ""
                                Nome = ""
                                anno = ""
                                Staffetta = True
                            Else
                                anno = CInt(ValoreCampo)
                            End If
                            'ElseIf (Len(Cognome & Nome) > 0 Or Len(Atleta) > 0) Then
                                'Anomalia = True
                            'End If
                        Case "Gara"
                            Gara = ControlloCampoGara(ValoreCampo)
                        Case "Tempo"
                            Tempo = ValoreCampo
                        Case "Gara1", "Gara2", "Gara3", "Gara4", "Gara5", "Gara6"
                            Gara = ControlloCampoGara(ValoreCampo)
                            CampiGara(ContaGare) = Gara
                            ContaGare = ContaGare + 1
                        Case "Tempo1", "Tempo2", "Tempo3", "Tempo4", "tempo5", "tempo6"
                            CampiTempo(ContaTempo) = Trim(ValoreCampo)
                            ContaTempo = ContaTempo + 1
                        Case "datadinascita", "datanascita"
                            If ValoreCampo <> "" Then
                                If Len(ValoreCampo) > 4 Then
                                    DataNascita = Trim(ValoreCampo)
                                    anno = DatePart("yyyy", CDate(DataNascita))
                                Else
                                    anno = CInt(ValoreCampo)
                                End If
                            End If
                        Case "Societa", "Società", "Soc"
                            Societa = Trim(ValoreCampo)
                        Case "CodiceFiscale", "CodFiscale", "CFiscale", "CodFisc", "CF"
                            CodFiscale = StrConv(Trim(ValoreCampo), vbUpperCase)
                            CodFiscale = Replace(CodFiscale, " ", "")
                            CodFiscale = Replace(CodFiscale, "-", "")
                            If CodFiscale = "" Then
                                CodFiscale = "0000000000000000"
                            End If
                        Case "CodiceFiscaleSocietà", "CodiceFiscaleSocieta", "CodFiscaleSocietà", "CodFiscaleSocieta", "CFiscaleSocietà", "CFiscaleSocieta", "CodFiscSocietà", "CodFiscSocieta", "CFSocietà", "CFSocieta"
                            CodFiscaleSocieta = StrConv(Trim(ValoreCampo), vbUpperCase)
                            CodFiscaleSocieta = Replace(CodFiscaleSocieta, " ", "")
                            CodFiscaleSocieta = Replace(CodFiscaleSocieta, "-", "")
                            If CodFiscaleSocieta = "" Then
                                CodFiscaleSocieta = "0000000000000000"
                            End If
                    End Select
                    On Error GoTo err_ImportaIscrizioniXls
                    rcsElencoCampi.MoveNext
                Loop
                rcsElencoCampi.Close
                Set rcsElencoCampi = Nothing
                If Len(Cognome & Nome) > 0 Or Len(Atleta) > 0 Or anomalia Then
                    InizioImportazione = 1
                    RigaVuota = 0
                    Set rcsIscrizioni = CurrentDb.OpenRecordset("ImportaIscrizioni")
                    If CodFiscale = "" Then
                        CodFiscale = "0000000000000000"
                    End If
                    If TipoFile = 3 Then 'file excel lega nazionale
                        ContatoreIscrizioni = ContatoreIscrizioni + ScriviIscrizioneTipo3(rcsIscrizioni, CodiceAtleta, Cognome, Nome, Atleta, DataNascita, Sesso, anno, CampiGara, CampiTempo, TipoAtleta, Staffetta, anomalia, Societa, CodFiscale)
                    ElseIf TipoFile = 1 Then 'riga campi gara nelle colonne
                        ContatoreIscrizioni = ContatoreIscrizioni + ScriviIscrizioneTipo1(rcsIscrizioni, rcsIscrizionixls, CodiceAtleta, Cognome, Nome, Atleta, DataNascita, Sesso, anno, TipoAtleta, Staffetta, Societa, CodFiscale)
                    ElseIf TipoFile = 4 Then 'file iscrizioni da risultati gare
                        Tempo = Replace(Tempo, """", " ")
                        Tempo = Replace(Tempo, "'", " ")
                        Call AggiungiIscrizioneDaRisultati(rcsIscrizioni, CodiceAtleta, Cognome, Nome, Atleta, Sesso, DataNascita, Tempo, Gara, anno, TipoAtleta, Staffetta, Societa, CodFiscale, Categoria, CodFiscaleSocieta)
                        ContatoreIscrizioni = ContatoreIscrizioni + 1
                    Else 'file iscrizioni con una riga per ogni gara
                        Tempo = Replace(Tempo, """", " ")
                        Tempo = Replace(Tempo, "'", " ")
                        Call AggiungiIscrizione(rcsIscrizioni, CodiceAtleta, Cognome, Nome, Atleta, Sesso, DataNascita, Tempo, Gara, anno, TipoAtleta, Staffetta, Societa, CodFiscale)
                        ContatoreIscrizioni = ContatoreIscrizioni + 1
                    End If
                    Staffetta = False
                    anomalia = False
                    CodiceAtleta = ""
                    Atleta = ""
                    Sesso = ""
                    anno = ""
                    Cognome = ""
                    Nome = ""
                    If Not rcsIscrizionixls.EOF Then
                        rcsIscrizionixls.MoveNext
                    Else
                        Exit Do
                    End If
                Else
                    If InizioImportazione = 1 Then
                        RigaVuota = RigaVuota + 1
                    End If
                    If RigaVuota > 20 Then Exit Do
                    If Not rcsIscrizionixls.EOF Then
                        rcsIscrizionixls.MoveNext
                    Else
                        Exit Do
                    End If
                End If
            Loop
            If RigaVuota > 20 Then Exit Do
        Else
            rcsIscrizionixls.Delete
        End If
        If Not rcsIscrizionixls.EOF Then
            rcsIscrizionixls.MoveNext
        Else
            Exit Do
        End If
    Loop
    If ContatoreIscrizioni = 0 Then
        MsgBox "ATTENZIONE!!!" & vbCrLf & vbCrLf & "NESSUNA ISCRIZIONE IMPORTATA." & vbCrLf & _
                "VERIFICARE CHE IL FILE EXCEL SIA CONFORME ALLE ISTRUZIONI DI COMPILAZIONE O CHE LE SOCIETA SIANO PRESENTI IN ARCHIVIO", _
                , "NESSUNA ISCRIZIONE IMPORTATA"
    Else
        Call ScartoColonneImpIscrizioni
        ImportaIscrizionixls = 0
    End If
exit_ImportaIscrizioniXls:
    On Error Resume Next
    rcsIscrizionixls.Close
    Set rcsIscrizionixls = Nothing
    rcsIscrizioni.Close
    Set rcsIscrizioni = Nothing
    rcsElencoCampi.Close
    Set rcsElencoCampi = Nothing
    CurrentDb.Execute "delete * from ImportIscrizioniNomiCampo"
    CurrentDb.Execute "delete * from ImportIscrizioniRigaCampi"
    Exit Function
err_ImportaIscrizioniXls:
    ImportaIscrizionixls = 2
    MsgBox "ATTENZIONE!!!" & vbCrLf & vbCrLf & "si è verificato un errore nell'importazione del file excel." & vbCrLf & _
    "Il messaggio di errore restituito dalla funzione è il seguente: " & _
    Format(Err.Description, ">")
    Resume exit_ImportaIscrizioniXls
End Function
Function ControlloCampoGara(ValoreCampo As String)
    ValoreCampo = Replace(ValoreCampo, " ", "")
    ValoreCampo = Replace(ValoreCampo, ".", "")
    ValoreCampo = Replace(ValoreCampo, "DORSO", "DO")
    ValoreCampo = Replace(ValoreCampo, "DS", "DO")
    ValoreCampo = Replace(ValoreCampo, "DR", "DO")
    ValoreCampo = Replace(ValoreCampo, "FARFALLA", "FA")
    ValoreCampo = Replace(ValoreCampo, "DELFINO", "FA")
    ValoreCampo = Replace(ValoreCampo, "DF", "FA")
    ValoreCampo = Replace(ValoreCampo, "DE", "FA")
    ValoreCampo = Replace(ValoreCampo, "DLF", "FA")
    ValoreCampo = Replace(ValoreCampo, "RANA", "RA")
    ValoreCampo = Replace(ValoreCampo, "RN", "RA")
    ValoreCampo = Replace(ValoreCampo, "MISTI", "MX")
    ValoreCampo = Replace(ValoreCampo, "MISTA", "MX")
    ValoreCampo = Replace(ValoreCampo, "MIX", "MX")
    ValoreCampo = Replace(ValoreCampo, "MI", "MX")
    ValoreCampo = Replace(ValoreCampo, "STILELIBERO", "SL")
    ValoreCampo = Replace(ValoreCampo, "STILE LIBERO", "SL")
    ValoreCampo = Replace(ValoreCampo, "STILE", "SL")
    ValoreCampo = Replace(ValoreCampo, "ST", "SL")
    ValoreCampo = Replace(ValoreCampo, "SLL", "SL")
    ValoreCampo = Replace(ValoreCampo, "STL", "SL")
    ControlloCampoGara = ValoreCampo
End Function
Function ScriviIscrizioneTipo1(rcsIscrizioni As Object, rcsIscrizionixls As Object, CodiceAtleta As String, Cognome As String, Nome As String, Atleta As String, DataNascita As String, Sesso As String, anno As String, TipoAtleta As String, Staffetta As Boolean, Societa As String, CodFiscale As String)
    Dim rcsElencoCampiGara As Object
    Dim Gara As String
    Dim strIndice As String
    Dim ContatoreIscrizioni As Integer
    Dim Tempo As String

    Set rcsElencoCampiGara = CreateObject("ADODB.Recordset")
    rcsElencoCampiGara.Open "qryImportIscrizioniRigaCampiGara", CurrentProject.Connection
    Do Until rcsElencoCampiGara.EOF
        strIndice = rcsElencoCampiGara!indice
        If Not IsNull(rcsIscrizionixls(strIndice)) Then
            If Trim$(rcsIscrizionixls(strIndice)) <> "" Then
                Gara = rcsElencoCampiGara!nomeCampo
                Tempo = Trim$(rcsIscrizionixls(strIndice))
                Tempo = Replace(Tempo, """", " ")
                Tempo = Replace(Tempo, "'", " ")
                Call AggiungiIscrizione(rcsIscrizioni, CodiceAtleta, Cognome, Nome, Atleta, Sesso, DataNascita, Tempo, Gara, anno, TipoAtleta, Staffetta, Societa, CodFiscale)
            End If
            ContatoreIscrizioni = ContatoreIscrizioni + 1
        End If
        rcsElencoCampiGara.MoveNext
    Loop
    ScriviIscrizioneTipo1 = ContatoreIscrizioni
End Function
Function ScriviIscrizioneTipo3(rcsIscrizioni As Object, CodiceAtleta As String, Cognome As String, Nome As String, Atleta As String, DataNascita As String, Sesso As String, anno As String, CampiGara, CampiTempo, TipoAtleta As String, Staffetta As Boolean, anomalia As Boolean, Societa As String, CodFiscale As String)
    Dim i As Integer
    Dim Tempo As String
    Dim Gara As String
    Dim ContatoreIscrizioni As Integer
    Dim risposta As Integer
    Dim CampoGaraValido As Boolean
    Dim testCodSocieta As String

    ScriviIscrizioneTipo3 = 0

    If IsNull([Forms]![Importaiscrizioni]![CodSocietà]) Or [Forms]![Importaiscrizioni]![CodSocietà] = "" Then
        testCodSocieta = Nz(DLookup("CodSocietà", "Società", "DescRicevuta = """ & Societa & """"), "X")
    Else
        testCodSocieta = [Forms]![Importaiscrizioni]![CodSocietà]
    End If
    If testCodSocieta = "X" Then
        Exit Function
    End If

    CampoGaraValido = True
    For i = LBound(CampiGara) To UBound(CampiGara)
        If Len(CampiGara(i)) >= 4 Then
            CampoGaraValido = False
            anomalia = False
            Tempo = Trim(CampiTempo(i))
            Tempo = Replace(Tempo, """", " ")
            Tempo = Replace(Tempo, "'", " ")
            If Tempo = "" Then Tempo = "x"
            Gara = CampiGara(i)
            Call AggiungiIscrizione(rcsIscrizioni, CodiceAtleta, Cognome, Nome, Atleta, Sesso, DataNascita, Tempo, Gara, anno, TipoAtleta, Staffetta, Societa, CodFiscale)
            ContatoreIscrizioni = ContatoreIscrizioni + 1
        ElseIf Staffetta Then
            Tempo = "x"
            If Len(CampiGara(i)) > 0 Then
                Gara = CampiGara(i)
                Call AggiungiIscrizione(rcsIscrizioni, CodiceAtleta, Cognome, Nome, Atleta, Sesso, DataNascita, Tempo, Gara, anno, TipoAtleta, Staffetta, Societa)
            ElseIf CampoGaraValido Then
                Gara = "-"
                Call AggiungiIscrizione(rcsIscrizioni, CodiceAtleta, Cognome, Nome, Atleta, Sesso, DataNascita, Tempo, Gara, anno, TipoAtleta, Staffetta, Societa)
            Else
                Exit For
            End If
            CampoGaraValido = False
        ElseIf anomalia Then
            Tempo = "x"
            Gara = "-"
            Call AggiungiIscrizione(rcsIscrizioni, CodiceAtleta, Cognome, Nome, Atleta, Sesso, DataNascita, Tempo, Gara, anno, TipoAtleta, Staffetta, Societa, CodFiscale)
            Exit For
        End If
    Next i
    ScriviIscrizioneTipo3 = ContatoreIscrizioni
End Function
Sub AggiungiIscrizioneDaRisultati(rcsIscrizioni As Object, CodiceAtleta As String, Cognome As String, Nome As String, Atleta As String, Sesso As String, DataNascita As String, Tempo As String, Gara As String, anno As String, TipoAtleta As String, Staffetta As Boolean, Societa As String, CodFiscale As String, Categoria As String, CodFiscaleSocieta As String)
    Dim Stringa As String
    Dim DistanzaTxt As String
    Dim Distanza As Integer
    Dim Min As Integer
    Dim Sec As Integer
    Dim Cent As Integer

    rcsIscrizioni.AddNew
    rcsIscrizioni!CodiceAtleta = CodiceAtleta
    rcsIscrizioni!Cognome = Cognome
    rcsIscrizioni!Nome = Nome
    If Len(Atleta) > 0 Then
        rcsIscrizioni!Atleta = Atleta
    Else
        rcsIscrizioni!Atleta = StrConv(Cognome & " " & Nome, vbProperCase)
    End If
    rcsIscrizioni!Sesso = Sesso
    If DataNascita <> "" Then
        rcsIscrizioni!DataNascita = CDate(DataNascita)
    End If
    If anno <> "" Then
        rcsIscrizioni!anno = anno
    End If
    rcsIscrizioni!Gara = Gara
    If Not IsNumeric(Left(Tempo, 1)) Then
        rcsIscrizioni!Min = 0
        rcsIscrizioni!Sec = 0
        rcsIscrizioni!Cent = 0
    Else
        Stringa = Tempo
        If Right(Stringa, 2) = "fp" Then
            rcsIscrizioni!FlagPunti = False
            Stringa = Replace(Stringa, "fp", "")
        End If
        On Error GoTo err_campogara
        DistanzaTxt = Left(Gara, Len(Gara) - 2)
        If InStr(1, DistanzaTxt, "X") > 0 Then
            Distanza = CInt(Left(Gara, 1)) * CInt(mID(Gara, 3, Len(Gara) - 4))
        Else
            Distanza = CInt(DistanzaTxt)
        End If
        If Distanza = 10000 Then
            Min = 0
            Sec = 0
            Cent = 0
        Else
            Min = TempoIsMin(Stringa, Distanza)
            If Stringa <> "" Then
                Sec = TempoIsSec(Stringa)
            Else
                Sec = 0
            End If
            If Stringa <> "" Then
                Cent = TempoIsCent(Stringa)
            Else
                Cent = 0
            End If
        End If
        rcsIscrizioni!Min = Min
        rcsIscrizioni!Sec = Sec
        rcsIscrizioni!Cent = Cent
    End If
    rcsIscrizioni!IdLocalità = [Forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    If Len([Forms]![Importaiscrizioni]![CodSocietà]) > 0 Then
        rcsIscrizioni!CodSocietà = [Forms]![Importaiscrizioni]![CodSocietà]
        rcsIscrizioni!CodiceRegione = [Forms]![Importaiscrizioni]![ImpostaRegione]
    Else
        rcsIscrizioni!CodSocietà = DLookup("CodSocietà", "Società", "società = """ & Societa & """")
        rcsIscrizioni!CodiceRegione = DLookup("CodRegSocietà", "Società", "società = """ & Societa & """")
    End If
    rcsIscrizioni!TipoAtleta = TipoAtleta
    rcsIscrizioni!Staffetta = Staffetta
    rcsIscrizioni!CodFiscale = CodFiscale
    rcsIscrizioni!Categoria = Categoria
    rcsIscrizioni!CodFiscaleSocieta = CodFiscaleSocieta
    rcsIscrizioni.Update
    Exit Sub
err_campogara:
    Distanza = 10000
    Resume Next
End Sub
Sub AggiungiIscrizione(rcsIscrizioni As Object, CodiceAtleta As String, Cognome As String, Nome As String, Atleta As String, Sesso As String, DataNascita As String, Tempo As String, Gara As String, anno As String, TipoAtleta As String, Staffetta As Boolean, Societa As String, Optional CodFiscale As String = "")
    Dim Stringa As String
    Dim DistanzaTxt As String
    Dim Distanza As Integer
    Dim Min As Integer
    Dim Sec As Integer
    Dim Cent As Integer

    rcsIscrizioni.AddNew
    rcsIscrizioni!CodiceAtleta = CodiceAtleta
    rcsIscrizioni!Cognome = Cognome
    rcsIscrizioni!Nome = Nome
    If Len(Atleta) > 0 Then
        rcsIscrizioni!Atleta = Atleta
    Else
        rcsIscrizioni!Atleta = StrConv(Cognome & " " & Nome, vbProperCase)
    End If
    rcsIscrizioni!Sesso = Sesso
    If DataNascita <> "" Then
        rcsIscrizioni!DataNascita = CDate(DataNascita)
    End If
    If anno <> "" Then
        rcsIscrizioni!anno = anno
    End If
    rcsIscrizioni!Gara = Gara
    If Not IsNumeric(Left(Tempo, 1)) Then
        rcsIscrizioni!Min = 0
        rcsIscrizioni!Sec = 0
        rcsIscrizioni!Cent = 0
    Else
        Stringa = Tempo
        If Right(Stringa, 2) = "fp" Then
            rcsIscrizioni!FlagPunti = False
            Stringa = Replace(Stringa, "fp", "")
        End If
        On Error GoTo err_campogara
        DistanzaTxt = Left(Gara, Len(Gara) - 2)
        If InStr(1, DistanzaTxt, "X") > 0 Then
            Distanza = CInt(Left(Gara, 1)) * CInt(mID(Gara, 3, Len(Gara) - 4))
        Else
            Distanza = CInt(DistanzaTxt)
        End If
        If Distanza = 10000 Then
            Min = 0
            Sec = 0
            Cent = 0
        Else
            Min = TempoIsMin(Stringa, Distanza)
            If Stringa <> "" Then
                Sec = TempoIsSec(Stringa)
            Else
                Sec = 0
            End If
            If Stringa <> "" Then
                Cent = TempoIsCent(Stringa)
            Else
                Cent = 0
            End If
        End If
        rcsIscrizioni!Min = Min
        rcsIscrizioni!Sec = Sec
        rcsIscrizioni!Cent = Cent
    End If
    rcsIscrizioni!IdLocalità = [Forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    If Len([Forms]![Importaiscrizioni]![CodSocietà]) > 0 Then
        rcsIscrizioni!CodSocietà = [Forms]![Importaiscrizioni]![CodSocietà]
        rcsIscrizioni!CodiceRegione = [Forms]![Importaiscrizioni]![ImpostaRegione]
    Else
        rcsIscrizioni!CodSocietà = DLookup("CodSocietà", "Società", "DescRicevuta = """ & Societa & """")
        rcsIscrizioni!CodiceRegione = DLookup("CodRegSocietà", "Società", "società = """ & Societa & """")
    End If
    rcsIscrizioni!TipoAtleta = TipoAtleta
    rcsIscrizioni!Staffetta = Staffetta
    rcsIscrizioni!CodFiscale = CodFiscale
    rcsIscrizioni.Update
    Exit Sub
err_campogara:
    Distanza = 10000
    Resume Next
End Sub
Sub AggiungiIscrizioneStaffettaXls(rcsIscrizioni As Object, Cognome1 As String, Cognome2 As String, Cognome3 As String, Cognome4 As String, Nome1 As String, Nome2 As String, Nome3 As String, Nome4 As String, SessoStaffetta As String, SessoAtleta1 As String, SessoAtleta2 As String, SessoAtleta3 As String, SessoAtleta4 As String, Anno1 As Integer, Anno2 As Integer, Anno3 As Integer, Anno4 As Integer, Tempo, Gara, TipoAtleta As String, Societa As String, CategoriaStaffetta As String, Optional Scarto As Integer)
    Dim Stringa As String
    Dim DistanzaTxt As String
    Dim Distanza As Integer
    Dim Min As Integer
    Dim Sec As Integer
    Dim Cent As Integer

    rcsIscrizioni.AddNew
    rcsIscrizioni!Sesso = SessoStaffetta
    rcsIscrizioni!Categoria = CategoriaStaffetta
    rcsIscrizioni!Atleta1 = StrConv(Cognome1 & " " & Nome1, vbProperCase)
    rcsIscrizioni!Atleta2 = StrConv(Cognome2 & " " & Nome2, vbProperCase)
    rcsIscrizioni!Atleta3 = StrConv(Cognome3 & " " & Nome3, vbProperCase)
    rcsIscrizioni!Atleta4 = StrConv(Cognome4 & " " & Nome4, vbProperCase)
    rcsIscrizioni!Sesso1 = SessoAtleta1
    rcsIscrizioni!Sesso2 = SessoAtleta2
    rcsIscrizioni!Sesso3 = SessoAtleta3
    rcsIscrizioni!Sesso4 = SessoAtleta4
    rcsIscrizioni!Anno1 = Anno1
    rcsIscrizioni!Anno2 = Anno2
    rcsIscrizioni!Anno3 = Anno3
    rcsIscrizioni!Anno4 = Anno4
    rcsIscrizioni!Gara = Gara
    If Not IsNumeric(Left(Tempo, 1)) Then
        rcsIscrizioni!Min = 0
        rcsIscrizioni!Sec = 0
        rcsIscrizioni!Cent = 0
    Else
        Stringa = Tempo
        If Right(Stringa, 2) = "fp" Then
            rcsIscrizioni!FlagPunti = False
            Stringa = Replace(Stringa, "fp", "")
        End If
        On Error GoTo err_campogara
        DistanzaTxt = Left(Gara, Len(Gara) - 2)
        If InStr(1, DistanzaTxt, "X") > 0 Then
            Distanza = CInt(Left(Gara, 1)) * CInt(mID(Gara, 3, Len(Gara) - 4))
        Else
            Distanza = CInt(DistanzaTxt)
        End If
        If Distanza = 10000 Then
            Min = 0
            Sec = 0
            Cent = 0
        Else
            Min = TempoIsMin(Stringa, Distanza)
            If Stringa <> "" Then
                Sec = TempoIsSec(Stringa)
            Else
                Sec = 0
            End If
            If Stringa <> "" Then
                Cent = TempoIsCent(Stringa)
            Else
                Cent = 0
            End If
        End If
        rcsIscrizioni!Min = Min
        rcsIscrizioni!Sec = Sec
        rcsIscrizioni!Cent = Cent
    End If
    rcsIscrizioni!IdLocalità = [Forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    If Len([Forms]![Importaiscrizioni]![CodSocietà]) > 0 Then
        rcsIscrizioni!CodSocietà = [Forms]![Importaiscrizioni]![CodSocietà]
        rcsIscrizioni!CodiceRegione = [Forms]![Importaiscrizioni]![ImpostaRegione]
    Else
        rcsIscrizioni!CodSocietà = DLookup("CodSocietà", "Società", "società = """ & Societa & """")
        rcsIscrizioni!CodiceRegione = DLookup("CodRegSocietà", "Società", "società = """ & Societa & """")
    End If
    rcsIscrizioni!TipoAtleta = TipoAtleta
    rcsIscrizioni!Staffetta = -1
    rcsIscrizioni.Update
    Exit Sub
err_campogara:
    Distanza = 10000
    Resume Next
End Sub
Function VerificaTestataIscrizioniXls(riga As String)
    VerificaTestataIscrizioniXls = True
    If InStr(1, riga, "Atleta", vbTextCompare) = 0 Then
        MsgBox "NELLA TESTATA DEL FILE MANCA IL CAMPO ATLETA", vbCritical, "TESTATA FILE NON CORRETTA"
        VerificaTestataIscrizioniXls = False
        Exit Function
    End If
    If InStr(1, riga, "Sesso", vbTextCompare) = 0 Then
        MsgBox "NELLA TESTATA DEL FILE MANCA IL CAMPO SESSO", vbCritical, "TESTATA FILE NON CORRETTA"
        VerificaTestataIscrizioniXls = False
        Exit Function
    End If
    If InStr(1, riga, "Anno", vbTextCompare) = 0 Then
        MsgBox "NELLA TESTATA DEL FILE MANCA IL CAMPO SESSO", vbCritical, "TESTATA FILE NON CORRETTA"
        VerificaTestataIscrizioniXls = False
        Exit Function
    End If
    'If InStr(1, Riga, "Gara", vbTextCompare) = 0 Then
        'MsgBox "NELLA TESTATA DEL FILE MANCA IL CAMPO GARA", vbCritical, "TESTATA FILE NON CORRETTA"
        'VerificaTestataIscrizioniXls = False
        'Exit Function
    'End If
    'If InStr(1, Riga, "Tempo", vbTextCompare) = 0 Then
        'MsgBox "NELLA TESTATA DEL FILE MANCA IL CAMPO TEMPO", vbCritical, "TESTATA FILE NON CORRETTA"
        'VerificaTestataIscrizioniXls = False
        'Exit Function
    'End If
End Function
Sub ControlloCampi(RigaCampi, separatore As String)
    Dim elencoCampi() As String
    Dim rcsCampi As Object
    Set rcsCampi = CreateObject("ADODB.Recordset")   ' late binding (era: As New ADODB.Recordset)
    Dim i As Integer
    Const sqlCampiValidi As String = "UPDATE ImportIscrizioniRigaCampi " & _
    "INNER JOIN ImportIscrizioniNomiCampo ON ImportIscrizioniRigaCampi.NomeCampo " & _
    "= ImportIscrizioniNomiCampo.NomeCampo SET ImportIscrizioniRigaCampi.Valido = True;"
    Const sqlAggOrdineCampi = "UPDATE ImportIscrizioniRigaCampi INNER JOIN " & _
    "ImportIscrizioniNomiCampoFissi ON ImportIscrizioniRigaCampi.NomeCampo = " & _
    "ImportIscrizioniNomiCampoFissi.NomeCampo SET " & _
    "ImportIscrizioniRigaCampi.Ordine = ImportIscrizioniNomiCampoFissi.Ordine"
    Const sqlAggCampoGaraErrato1 As String = "UPDATE ImportIscrizioniRigaCampi SET ImportIscrizioniRigaCampi.NomeCampo = Replace([nomeCampo],""dr"",""DO"") WHERE ImportIscrizioniRigaCampi.Ordine >90"
    Const sqlAggCampoGaraErrato2 As String = "UPDATE ImportIscrizioniRigaCampi SET ImportIscrizioniRigaCampi.NomeCampo = Replace([nomeCampo],""ds"",""DO"") WHERE ImportIscrizioniRigaCampi.Ordine >90"
    Const sqlAggCampoGaraErrato3 As String = "UPDATE ImportIscrizioniRigaCampi SET ImportIscrizioniRigaCampi.NomeCampo = Replace([nomeCampo],""df"",""FA"") WHERE ImportIscrizioniRigaCampi.Ordine >90"
    Const sqlAggCampoGaraErrato4 As String = "UPDATE ImportIscrizioniRigaCampi SET ImportIscrizioniRigaCampi.NomeCampo = Replace([nomeCampo],""rn"",""RA"") WHERE ImportIscrizioniRigaCampi.Ordine >90"
    Const sqlAggCampoGaraErrato5 As String = "UPDATE ImportIscrizioniRigaCampi SET ImportIscrizioniRigaCampi.NomeCampo = Replace([nomeCampo],""mix"",""MX"") WHERE ImportIscrizioniRigaCampi.Ordine >90"
    Const sqlAggCampoGaraErrato6 As String = "UPDATE ImportIscrizioniRigaCampi SET ImportIscrizioniRigaCampi.NomeCampo = Replace([nomeCampo],""."","""") WHERE ImportIscrizioniRigaCampi.Ordine >90"

    CurrentDb.Execute ("delete * from ImportIscrizioniRigaCampi")
    elencoCampi = Split(RigaCampi, separatore)
    rcsCampi.Open "ImportIscrizioniRigaCampi", CurrentProject.Connection, adOpenKeyset, adLockOptimistic
    For i = LBound(elencoCampi) To UBound(elencoCampi) Step 2
        If elencoCampi(i) <> "" Then
            rcsCampi.AddNew
            rcsCampi!nomeCampo = elencoCampi(i)
            rcsCampi!indice = elencoCampi(i + 1)
            rcsCampi.Update
        End If
    Next i
    DoCmd.OpenQuery ("cmdCorreggiNomiCampo")
    CurrentDb.Execute (sqlCampiValidi)
    CurrentDb.Execute (sqlAggOrdineCampi)
    CurrentDb.Execute (sqlAggCampoGaraErrato1)
    CurrentDb.Execute (sqlAggCampoGaraErrato2)
    CurrentDb.Execute (sqlAggCampoGaraErrato3)
    CurrentDb.Execute (sqlAggCampoGaraErrato4)
    CurrentDb.Execute (sqlAggCampoGaraErrato5)
    CurrentDb.Execute (sqlAggCampoGaraErrato6)
    rcsCampi.Close
    Set rcsCampi = Nothing
End Sub
Sub ScartoColonneImpIscrizioni()
    Dim rcsScarti As Object
    Set rcsScarti = CreateObject("ADODB.Recordset")   ' late binding (era: As New ADODB.Recordset)
    Dim NomeFileScarti As String
    Dim PercorsoSalvataggio As String
    Dim risposta As Integer
    Const sqlScarti As String = "SELECT ImportIscrizioniRigaCampi.NomeCampo FROM ImportIscrizioniRigaCampi WHERE ImportIscrizioniRigaCampi.Valido=No"

    rcsScarti.Open sqlScarti, CurrentProject.Connection
    If Not rcsScarti.EOF Then
        NomeFileScarti = "ScartiColonneIscrizioni.txt"
        PercorsoSalvataggio = PercorsoDatabase & "AppoggioFile\"
        If Dir(PercorsoSalvataggio, vbDirectory) = "" Then
            MkDir (PercorsoSalvataggio)
        End If
        NomeFileScarti = PercorsoSalvataggio & NomeFileScarti
        On Error Resume Next
        Kill NomeFileScarti
        Open NomeFileScarti For Output As #1
        Print #1, "ELENCO DELLE COLONNE SCARTATE NELL'IMPORTAZIONE DELLE ISCRIZIONI DA TABELLA EXCEL"
        Print #1, Forms!LocalitàDati!Località & " --- " & Forms!LocalitàDati!DataManifestazione & " --- " & Forms!Importaiscrizioni!CodSocietà.Column(1)
        Print #1, ""
        Print #1, ""
        Print #1, "Gli scarti sono causati da:"
        Print #1, ""
        Print #1, " - Inserimento personalizzato di colonne "
        Print #1, " - Colonne relative a codici gara non riconosciuti"
        Print #1, ""
        Print #1, ""
        Print #1, "------------------------------------------------------------------"
        Print #1, ""
        Dim recordScarti As String
        Do Until rcsScarti.EOF
            Print #1, rcsScarti!nomeCampo; Tab(3)
            rcsScarti.MoveNext
        Loop
        Close #1
        rcsScarti.Close
        Set rcsScarti = Nothing
    End If
End Sub
Function VerificaCodiceAtleta(SiglaRegione As String)
    Dim rcsIscrizioni As Object
    Set rcsIscrizioni = CreateObject("ADODB.Recordset")   ' late binding (era: As New ADODB.Recordset)
    Dim TestRegione As String
    Dim Codicetemp As String
    Dim Differenza As Integer
    Dim i As Integer
    Dim TestLunghezza As Integer
    Dim PrefissoCodice As String
    Dim LunghezzaCodiceAtleta As Integer

    rcsIscrizioni.Open "ImportaIscrizioni", CurrentProject.Connection, adOpenKeyset, adLockOptimistic
    PrefissoCodice = ""
    LunghezzaCodiceAtleta = Forms!Parametri!LunghezzaCodice
    Do Until rcsIscrizioni.EOF
        If Len(rcsIscrizioni!CodiceAtleta) > 0 Then
            If Len(rcsIscrizioni!CodiceAtleta) <> LunghezzaCodiceAtleta Then
                If Left(rcsIscrizioni!CodiceAtleta, 1) >= "A" And Left(rcsIscrizioni!CodiceAtleta, 1) <= "z" Then
                    i = 4
                    TestRegione = mID(rcsIscrizioni!CodiceAtleta, 1, 3)
                    If Not IsNull(DLookup("Regione", "Regioni", "Codice = '" & TestRegione & "'")) Then
                        SiglaRegione = TestRegione
                    End If
                Else
                    i = 1
                End If
                TestLunghezza = Len(rcsIscrizioni!CodiceAtleta)
                Do While (i <= TestLunghezza And (Asc(mID(rcsIscrizioni!CodiceAtleta, i, 1)) < Asc(1) Or Asc(mID(rcsIscrizioni!CodiceAtleta, i, 1)) > Asc(9)))
                    i = i + 1
                Loop
                Codicetemp = mID(rcsIscrizioni!CodiceAtleta, i)
                Differenza = Forms!Parametri!LunghezzaProgressivo - Len(Codicetemp)
                If Differenza > 0 Then
                    rcsIscrizioni!CodiceAtleta = SiglaRegione & String(Differenza, "0") & Codicetemp
                    rcsIscrizioni.Update
                End If
            End If
        End If
        rcsIscrizioni.MoveNext
    Loop
End Function
Function TempoIsMin(Stringa, Optional Distanza As Integer = 0)
    Dim lunghezza As Integer
    Dim i As Integer
    Dim Test As String
    Dim valore As Integer

    valore = 1000
    lunghezza = Len(Stringa)
    For i = 1 To lunghezza
        Test = mID(Stringa, i, 1)
        If Not IsNumeric(Test) Then
            valore = CInt(Left(Stringa, i - 1))
            Do While Not IsNumeric(Test) And i < lunghezza
                i = i + 1
                Test = mID(Stringa, i, 1)
            Loop
            Exit For
        End If
    Next i
    If valore = 1000 Then
        valore = CInt(Stringa)
    ElseIf valore < 10 Then
        TempoIsMin = valore
        If lunghezza > i Then
            Stringa = Right(Stringa, lunghezza - i + 1)
        Else
            Stringa = ""
        End If
    ElseIf Distanza > 400 Then
        TempoIsMin = valore
        If lunghezza >= i Then
            Stringa = Right(Stringa, lunghezza - i + 1)
        Else
            Stringa = ""
        End If
    Else
        TempoIsMin = 0
    End If
End Function
Function TempoIsSec(Stringa)
    Dim lunghezza As Integer
    Dim i As Integer
    Dim Test As String
    Dim valore As Integer

    valore = 1000
    lunghezza = Len(Stringa)
    For i = 1 To lunghezza
        Test = mID(Stringa, i, 1)
        If Not IsNumeric(Test) Then
            valore = CInt(Left(Stringa, i - 1))
            Do While Not IsNumeric(Test) And i < lunghezza
                i = i + 1
                Test = mID(Stringa, i, 1)
            Loop
            Exit For
        End If
    Next i
    If valore = 1000 Then
        TempoIsSec = CInt(Stringa)
        Stringa = ""
    Else
        TempoIsSec = valore
        Stringa = Right(Stringa, lunghezza - i + 1)
    End If
End Function
Function TempoIsCent(Stringa)
    Dim lunghezza As Integer
    Dim i As Integer
    Dim Test As String

    lunghezza = Len(Stringa)
    i = 1
    Test = mID(Stringa, i, 1)
    Do While IsNumeric(Test) And i < lunghezza
        i = i + 1
        Test = mID(Stringa, i, 1)
    Loop
    Stringa = Left(Stringa, i)
    If IsNumeric(Stringa) Then
        lunghezza = Len(Stringa)
        If lunghezza > 1 Then
            TempoIsCent = CInt(Stringa)
        Else
            TempoIsCent = CInt(Stringa) * 10
        End If
    Else
        TempoIsCent = 0
    End If
End Function
Function delSpazi(valore As String)
    Dim SenzaSpazi As String
    SenzaSpazi = Trim(valore)
    Do While InStr(1, SenzaSpazi, "  ") > 0
        SenzaSpazi = Replace(SenzaSpazi, "  ", " ")
    Loop
    delSpazi = SenzaSpazi
    'delSpazi = Excel.WorksheetFunction.Trim(Valore)
End Function
Function ReportPdf()
    If CurrentObjectType = acReport Then
        ConvertReportToPDF (CurrentObjectName)
    End If
End Function
Public Sub CreateDesktopShortcut(strShortcutTitle As String, Optional strTargetPath _
                                As String = "", Optional strArgomenti As String = "")
On Error Resume Next

    Dim oShell As Object
    Dim oShortcut As Object
    Dim vItem As Variant
    Dim vType As Variant

    Set oShell = CreateObject("WScript.Shell")

    If strTargetPath = "" Then
        strTargetPath = CurrentDb.Name
    End If

    For Each vItem In oShell.SpecialFolders
        If mID(vItem, Len(vItem) - 6, 7) = "Desktop" And (InStr(1, vItem, "All Users") > 0 Or InStr(1, vItem, "Public") > 0) Then
            Set oShortcut = oShell.CreateShortcut(vItem & "\" & strShortcutTitle & ".lnk")
            oShortcut.TargetPath = strTargetPath
            oShortcut.Arguments = strArgomenti
            oShortcut.Save
            Exit For
        End If
    Next

End Sub
Function LinkPerDeskTop()
    Dim strDescLink As String
    Dim strDescComando As String
    Dim strArgomenti As String

    strDescLink = "Master"
    strDescComando = """" & PercorsoApp() & """"
    strArgomenti = " /decompile """ & CurrentDb.Name & """ /cmd FIN"
    Call CreateDesktopShortcut(strDescLink, strDescComando, strArgomenti)
End Function
Sub MyShell(ByVal Percorso As String, ByVal windowstyle As Integer, ByVal Attendi As Boolean)
    Dim wshell As Object
    Set wshell = CreateObject("WScript.shell")
    wshell.Run Percorso, windowstyle, Attendi
    Set wshell = Nothing
End Sub
Function PercorsoApp()
On Error GoTo Err_percorsoapp
    Dim retVal As Long
    Dim hModule As Long
    Dim lpFileName As String
    Dim nSize As Long

    lpFileName = String$(255, Chr(0))
    nSize = 255
    retVal = GetModuleFileName(hModule, lpFileName, nSize)
    If retVal Then
       PercorsoApp = Left$(lpFileName, retVal)
    End If
exit_percorsoapp:
    Exit Function

Err_percorsoapp:
    GestisciErrore "PercorsoApp"   ' revisione: messaggio + registro + ripristino avvisi (era: MsgBox Err.Description)
    Resume exit_percorsoapp
End Function
Function CreaZip_old(ByVal destinazione As String, ParamArray ElencoFile())
On Error GoTo err_CreaZip_old
    Dim objZip
    Dim intX As Integer
    Dim intLBound As Integer
    Dim intUBound As Integer
    Dim strElenco As String
    intLBound = LBound(ElencoFile)
    intUBound = UBound(ElencoFile)
    If intUBound >= intLBound Then
        For intX = intLBound To intUBound
            strElenco = strElenco & ElencoFile(intX) & ","
        Next
        strElenco = Left(strElenco, Len(strElenco) - 1)
        Set objZip = CreateObject("XStandard.Zip")
        objZip.Pack strElenco & "", destinazione
        CreaZip_old = objZip.ErrorDescription
    Else
        CreaZip_old = "Elenco dei file da comprimere non valido"
    End If
exit_CreaZip_old:
    On Error Resume Next
    Set objZip = Nothing
    Exit Function
err_CreaZip_old:
    CreaZip_old = Err.Description
    Resume exit_CreaZip_old
End Function
Function CreaZip(ByVal destinazione As String, sorgente As String)
On Error GoTo err_CreaZip
    Dim intX As Integer
    Dim intLBound As Integer
    Dim DosCommand As String
    Dim retVal As Integer
    Dim WshShell As Object

    DosCommand = PercorsoDatabase & "7za.exe a -tzip " & destinazione & " " & sorgente
    Set WshShell = VBA.CreateObject("WScript.Shell")
    retVal = WshShell.Run(DosCommand, 7, True)
exit_CreaZip:
    On Error Resume Next
    Kill PercorsoDatabase & "Temp.mdb"
    Exit Function
err_CreaZip:
    CreaZip = Err.Description
    Resume exit_CreaZip
End Function
Function DecomprimiZip_old(ByVal strNomeArchivio As String, ByVal strDestinazione As String, ByRef FileOri As String)
On Error GoTo err_DecomprimiZip_old
    Dim objZip

    Set objZip = CreateObject("XStandard.Zip")
    objZip.UnPack strNomeArchivio & "", strDestinazione
    DecomprimiZip_old = objZip.ErrorDescription
    If DecomprimiZip_old = "" Then
        FileOri = objZip.Contents(strNomeArchivio).Item(0).Name
    End If
exit_DecomprimiZip_old:
    On Error Resume Next
    Set objZip = Nothing
    Exit Function
err_DecomprimiZip_old:
    DecomprimiZip_old = Err.Description
    Resume exit_DecomprimiZip_old
End Function
Function DecomprimiZip(ByVal strNomeArchivio As String, ByVal strDestinazione As String, ByRef FileOri As String)
On Error GoTo err_DecomprimiZip
    Dim WshShell As Object
    Dim DosCommand As String
    Dim retVal As Integer

    DosCommand = PercorsoDatabase & "7za.exe" & " e " & strNomeArchivio & " -y"
    Set WshShell = VBA.CreateObject("WScript.Shell")
    retVal = WshShell.Run(DosCommand, 7, True)
exit_DecomprimiZip:
    On Error Resume Next
    Exit Function
err_DecomprimiZip:
    DecomprimiZip = Err.Description
    Resume exit_DecomprimiZip
End Function
Public Sub CloseAllExcept(ParamArray DontClose())
    Dim intCount As Integer
    Dim intX As Integer
    Dim intLBound As Integer
    Dim intUBound As Integer
    Dim strTest As String
    intLBound = LBound(DontClose)
    intUBound = UBound(DontClose)
    If intUBound >= intLBound Then
        strTest = " IN ("
        For intX = intLBound To intUBound
            strTest = strTest & "'" & DontClose(intX) & "', "
        Next
        strTest = Left(strTest, Len(strTest) - 2) & ")"
        intCount = Forms.Count - 1
        For intX = intCount To 0 Step -1
            If Eval("'" & Forms(intX).Name & "'" & strTest) <> True Then
                DoCmd.Close acForm, Forms(intX).Name
            End If
        Next
    End If
End Sub
Sub ConnectOutput(dbsTemp As Object, _
    strTabella As String, strConness As String, _
    strOrigineTabella As String)

    Dim tdfCollegata As Object
    Dim rstCollegata As Object
    Dim intTemp As Integer

    Set tdfCollegata = dbsTemp.CreateTableDef(strTabella)

    tdfCollegata.Connect = strConness
    tdfCollegata.SourceTableName = strOrigineTabella
    dbsTemp.TableDefs.Append tdfCollegata

End Sub
Public Function VerificaCollegamenti() As Boolean
    ' Collega all'avvio le tabelle all'archivio dati giusto.
    ' Revisione 16/12/2026: le impostazioni della postazione (percorso di rete,
    ' prechiamata) si leggono da Master.ini (modPercorsi) invece che dalla
    ' tabella Parametri, e l'archivio viene verificato prima di collegarlo
    ' (TrovaArchivio). Se l'archivio di rete non risponde si chiede all'utente.
    Dim percorsoRete As String
    Dim Comitato As String
    Dim prechiamata As Integer
    Dim db As Object

    Comitato = UCase$(Trim$(Nz(Forms!inizio!Comitato, "FIN")))
    LeggiImpostazioniCollegamento Comitato, percorsoRete, prechiamata
    If Not TrovaArchivio(Comitato, percorsoRete) Then Exit Function

    If Len(percorsoRete) = 0 Then
        prechiamata = 0                     ' la prechiamata ha senso solo con l'archivio di rete
    ElseIf prechiamata = -1 Then
        ' modalita' mai salvata: la si ricava dai collegamenti attuali
        ' (anagrafica in rete e stagione in locale = postazione prechiamata)
        prechiamata = 0
        Set db = CurrentDb
        If StrComp(PercorsoTabellaDati(db.TableDefs("MeetingAtleti")), percorsoRete, vbTextCompare) = 0 _
           And StrComp(PercorsoTabellaDati(db.TableDefs("Stagione")), percorsoRete, vbTextCompare) <> 0 Then
            prechiamata = 1
        End If
    End If
    If Not CollegaTabelle(percorsoRete, Comitato, prechiamata) Then Exit Function

    SalvaConfigurazioneCollegamento percorsoRete, prechiamata
    Forms!Parametri.Requery
    VerificaCollegamenti = True
End Function

Public Function CollegaTabelle(Optional ByVal NewPath As String, Optional ByVal cmd As String, _
                              Optional ByVal prechiamata As Integer = 0) As Boolean
    Dim fs As Object
    Dim db As Object
    Dim tbl As Object
    Dim piano As Object
    Dim precedenti As Object
    Dim percorsoAttuale As String
    Dim percorsoAnagrafica As String
    Dim percorsoStagione As String
    Dim percorsoLocale As String
    Dim percorsoDati As String
    Dim percorsoTempi As String
    Dim percorsoNuovo As String
    Dim Nome As Variant
    Dim Dettaglio As String
    Dim erroreRipristino As String

    On Error GoTo errore
    Set fs = CreateObject("Scripting.FileSystemObject")
    Set db = CurrentDb
    Set piano = CreateObject("Scripting.Dictionary")
    Set precedenti = CreateObject("Scripting.Dictionary")
    If Len(cmd) = 0 Then cmd = Nz(Forms!inizio!Comitato, "")
    Select Case UCase$(Trim$(cmd))
        Case "FIN": cmd = "Fin"
        Case "UISP": cmd = "Uisp"
        Case Else: Err.Raise vbObjectError + 1855, , "Comitato sconosciuto: " & cmd
    End Select
    percorsoLocale = fs.BuildPath(CurrentProject.path, "MeetingDati" & cmd & ".mdb")
    percorsoDati = percorsoLocale
    If Len(NewPath) > 0 Then percorsoDati = fs.GetAbsolutePathName(NewPath)
    percorsoTempi = fs.BuildPath(CurrentProject.path, "TabelleTempi" & cmd & ".mdb")
    percorsoAnagrafica = PercorsoTabellaDati(db.TableDefs("MeetingAtleti"))
    percorsoStagione = PercorsoTabellaDati(db.TableDefs("Stagione"))

    If Not fs.FileExists(percorsoDati) Then Err.Raise vbObjectError + 1856, , "Archivio dati assente: " & percorsoDati
    If prechiamata <> 0 And Not fs.FileExists(percorsoLocale) Then
        Err.Raise vbObjectError + 1856, , "Archivio locale per la prechiamata assente: " & percorsoLocale
    End If
    For Each tbl In db.TableDefs
        percorsoAttuale = PercorsoTabellaDati(tbl)
        percorsoNuovo = ""
        If Len(percorsoAttuale) > 0 Then
            Select Case LCase$(fs.GetFileName(percorsoAttuale))
                Case "tabelletempifin.mdb", "tabelletempiuisp.mdb"
                    percorsoNuovo = percorsoTempi
                Case Else
                    If StrComp(percorsoAttuale, percorsoAnagrafica, vbTextCompare) = 0 Or _
                       StrComp(percorsoAttuale, percorsoStagione, vbTextCompare) = 0 Or _
                       LCase$(fs.GetFileName(percorsoAttuale)) = "meetingdatifin.mdb" Or _
                       LCase$(fs.GetFileName(percorsoAttuale)) = "meetingdatiuisp.mdb" Then
                        percorsoNuovo = percorsoDati
                        If prechiamata <> 0 Then
                            Select Case LCase$(tbl.Name)
                                Case "meetingiscritti", "meetingiscrizioni", "località", "meetingatleti", "staffette", "passaggi", "combinata", _
                                     "classifichecombinate", "classifichecombinategare", "carichiiscrizioni"
                                Case Else: percorsoNuovo = percorsoLocale
                            End Select
                        End If
                    End If
            End Select
        End If
        If Len(percorsoNuovo) > 0 Then piano.Add tbl.Name, percorsoNuovo
    Next

    If Not piano.Exists("MeetingAtleti") Then Err.Raise vbObjectError + 1857, , "Collegamento MeetingAtleti non individuato."
    For Each Nome In piano.Keys
        If Not fs.FileExists(piano(Nome)) Then Err.Raise vbObjectError + 1856, , "File collegato assente: " & piano(Nome)
    Next
    ' Il modello e l'archivio scelto hanno ciascuno la propria versione.
    Aggiornamento percorsoDati, cmd
    If prechiamata <> 0 And StrComp(percorsoDati, percorsoLocale, vbTextCompare) <> 0 Then
        Aggiornamento percorsoLocale, cmd, False
    End If

    For Each Nome In piano.Keys
        Set tbl = db.TableDefs(CStr(Nome))
        If StrComp(PercorsoTabellaDati(tbl), piano(Nome), vbTextCompare) <> 0 Or _
           StrComp(tbl.Name, "MeetingAtleti", vbTextCompare) = 0 Or _
           StrComp(tbl.Name, "MeetingIscritti", vbTextCompare) = 0 Or _
           StrComp(tbl.Name, "MeetingIscrizioni", vbTextCompare) = 0 Or _
           StrComp(tbl.Name, "Staffette", vbTextCompare) = 0 Or _
           StrComp(tbl.Name, "LocalitàTurni", vbTextCompare) = 0 Or _
           StrComp(tbl.Name, "ClassificaSocietà", vbTextCompare) = 0 Then
            precedenti.Add tbl.Name, tbl.Connect
            tbl.Connect = ";DATABASE=" & piano(Nome)
            tbl.RefreshLink
        End If
    Next
    ' 26/12/2026: le tabelle delle classifiche combinate a punti nascono con
    ' l'aggiornamento dell'archivio (Utility.CreaClassificheCombinate, appena
    ' eseguito). Al primo avvio della nuova versione il collegamento nel
    ' programma non c'e' ancora: si crea qui. Dalle volte successive le due
    ' tabelle seguono le altre nel giro qui sopra.
    CollegaTabellaMancante db, "ClassificheCombinate", percorsoDati
    CollegaTabellaMancante db, "ClassificheCombinateGare", percorsoDati
    ' 01/01/2027: carichi CSV delle iscrizioni, nello stesso archivio delle
    ' iscrizioni. CarichiAvvio recupera il carico rimasto nel programma e toglie
    ' quelli delle manifestazioni concluse; non blocca mai l'avvio.
    CollegaTabellaMancante db, TABELLA_CARICHI, percorsoDati
    CarichiAvvio UCase$(cmd)
    ' 02/01/2027: codici delle squalifiche del tracciato FIN (tabella locale del
    ' programma, modTracciatoFin). Anche questa non blocca mai l'avvio.
    AllineaTracciatoFin
    CollegaTabelle = True
    Exit Function

errore:
    Dettaglio = Err.Description
    On Error Resume Next
    If Not precedenti Is Nothing Then
        For Each Nome In precedenti.Keys
            Err.Clear
            Set tbl = db.TableDefs(CStr(Nome))
            tbl.Connect = precedenti(Nome)
            tbl.RefreshLink
            If Err.Number <> 0 Then erroreRipristino = vbCrLf & "Chiudere Access e verificare i collegamenti prima di riaprire."
        Next
    End If
    MsgBox "Collegamento archivi interrotto." & vbCrLf & Dettaglio & erroreRipristino, vbExclamation
End Function

' Crea il collegamento a una tabella dell'archivio, se nel programma manca.
Private Sub CollegaTabellaMancante(ByVal db As Object, ByVal Nome As String, ByVal percorsoArchivio As String)
    Dim tbl As Object
    For Each tbl In db.TableDefs
        If StrComp(tbl.Name, Nome, vbTextCompare) = 0 Then Exit Sub
    Next
    Call ConnectOutput(db, Nome, ";DATABASE=" & percorsoArchivio, Nome)
    db.TableDefs.Refresh
End Sub

Public Sub SalvaConfigurazioneCollegamento(ByVal percorsoRete As String, ByVal prechiamata As Integer)
    Dim Comitato As String
    Comitato = UCase$(Trim$(Nz(Forms!inizio!Comitato, "")))
    CurrentDb.Execute "UPDATE [Parametri] SET [Command]=" & TestoCollegamento(Comitato) & _
                      ", [Percorso]=" & TestoCollegamento(PercorsoDatabase) & _
                      ", [PercorsoRete]=" & TestoCollegamento(percorsoRete) & _
                      ", [CollegamentoPrechiamata]=" & IIf(prechiamata <> 0, "2", "1") & _
                      " WHERE [Comitato]=" & TestoCollegamento(Comitato), DbFailOnError
    ' Revisione 16/12/2026: la fonte principale e' Master.ini (resta anche dopo
    ' un aggiornamento del programma); Parametri viene tenuta allineata.
    SalvaImpostazioniCollegamento Comitato, percorsoRete, prechiamata
End Sub

Private Function PercorsoTabellaDati(ByVal tbl As Object) As String
    Const prefisso As String = ";DATABASE="
    If StrComp(Left$(tbl.Connect, Len(prefisso)), prefisso, vbTextCompare) = 0 Then
        PercorsoTabellaDati = mID$(tbl.Connect, Len(prefisso) + 1)
    End If
End Function

Private Function TestoCollegamento(ByVal valore As String) As String
    TestoCollegamento = "'" & Replace(valore, "'", "''") & "'"
End Function
Sub SeparaCognomeNome(ByVal NomeRcs As String)
On Error GoTo Error_SeparaCognomeNome
    Dim sqlTxt As String
    Dim rcsIscrizioni As Object
    Set rcsIscrizioni = CreateObject("ADODB.Recordset")   ' late binding (era: As New ADODB.Recordset)
    Dim Nome As String
    Dim Cognome As String
    Dim Test As Integer
    Dim ContaSeparazioni As Integer
    Dim UltimaPosizione As String
    Dim Atleta As String

    rcsIscrizioni.Open NomeRcs, CurrentProject.Connection, adOpenKeyset, adLockOptimistic
    Do Until rcsIscrizioni.EOF
        Atleta = delSpazi(rcsIscrizioni!Atleta)
        ContaSeparazioni = 0
        UltimaPosizione = -1
        Do
            Test = InStrRev(Atleta, " ", UltimaPosizione)
            If Test > 0 Then
                ContaSeparazioni = ContaSeparazioni + 1
                UltimaPosizione = Test - 1
            Else
                Exit Do
            End If
        Loop
        UltimaPosizione = UltimaPosizione + 1
        If ContaSeparazioni > 1 Then
            If UltimaPosizione <= 4 Or Left(Atleta, UltimaPosizione - 1) = "dello" Or Left(Atleta, UltimaPosizione - 1) = "della" Or Left(Atleta, UltimaPosizione - 1) = "delle" Then
                UltimaPosizione = InStr(UltimaPosizione + 1, Atleta, " ")
            End If
        End If
        If UltimaPosizione > 0 Then
            Nome = mID(Atleta, UltimaPosizione + 1)
            Cognome = Left(Atleta, UltimaPosizione - 1)
        Else
            Cognome = Atleta
            Nome = "-"
        End If
        rcsIscrizioni!Nome = Nome
        rcsIscrizioni!Cognome = Cognome
        rcsIscrizioni.Update
        rcsIscrizioni.MoveNext
    Loop
    rcsIscrizioni.Close
    Set rcsIscrizioni = Nothing
exit_SeparaCognomeNome:
    On Error Resume Next
    rcsIscrizioni.Close
    Set rcsIscrizioni = Nothing
    Exit Sub
Error_SeparaCognomeNome:
    GestisciErrore "SeparaCognomeNome"   ' revisione: messaggio + registro + ripristino avvisi (era: MsgBox Err.Description)
    Resume exit_SeparaCognomeNome
End Sub
Function PrimatiManifestazione()
    Dim NomeFile As String
    Dim Percorso As String
    Dim DocName As String
    Dim risposta As Integer

    DoCmd.SetWarnings False
    CurrentDb.Execute "delete * from PrimatiPerLocalita where idlocalità = " & Forms!LocalitàDati!IdLocalità
    DoCmd.OpenQuery "cmdAccodaPrimatiPerLocalità"
    DoCmd.OpenQuery "cmdAccodaPrimatiStaffettePerLocalità"
    'DoCmd.OpenQuery "cmdAccodaPrimatiStaffettePerLocalità2"
    NomeFile = Replace(Forms!LocalitàDati!Località, ".", "")
    NomeFile = Replace(NomeFile, "'", "")
    NomeFile = Replace(NomeFile, " ", "")
    NomeFile = Replace(NomeFile, """", "")
    NomeFile = Replace(NomeFile, "/", "-")
    NomeFile = Replace(NomeFile, "\", "-")
    NomeFile = NomeFile & "_Primati.doc"
    Percorso = PercorsoDatabase & "AppoggioFile\"
    If Dir(Percorso, vbDirectory) = "" Then
        MkDir (Percorso)
    End If
    NomeFile = Percorso & NomeFile
    DocName = "PrimatiPerLocalità"
    risposta = StampaSuFile(DocName, NomeFile)
    DoCmd.OpenReport "PrimatiPerLocalità", A_PREVIEW
End Function
Sub Combinata()
On Error GoTo error_Combinata
    Dim risposta As Integer
    DoCmd.SetWarnings False

     CurrentDb.Execute "Delete * from CodiciAtletaDaCancTemp"
    'Numero gare x combinata
    CurrentDb.Execute "delete * from CombinataNumGare"
    DoCmd.OpenQuery "cmdAccodaNumGareCombinata"

    'Reset record Combinata
    risposta = resetCombinata(1)

    'Reset penalità aggiunte in Meetingiscrizioni
    'DoCmd.OpenQuery "cmdResetPenalitàMeetingIscrizioni"

    'Aggiorno IdCombinata in MeetingIscrizioni
    DoCmd.OpenQuery "cmdAggIdCombinataMeetingiscrizioni"

    'accodo atleti da cancellare (non partecipanti ad alcuna gara)
    If Forms!LocalitàDati!PenalitaSqualifica Then
        'Ripulisco e accodo peggiori tempi sommando penalizzazione per squalifiche
        CurrentDb.Execute "delete * from CombinataPenalitaSqualifiche"
        DoCmd.OpenQuery "cmdAccodaCombinataPenalitaSqualifiche"
        DoCmd.OpenQuery "cmdAccodaAtletiEsclusiCombinata1nosqualifiche"
    Else
        DoCmd.OpenQuery "cmdAccodaAtletiEsclusiCombinata1"
    End If
    'accodo alla tabella combinata dettaglio
    DoCmd.OpenQuery "cmdAccodaGareCombinataAtleta"

    'accodo atleti da cancellare senza tutte le gare della combinata
    DoCmd.OpenQuery "cmdAccodaAtletiCombinataDaCancNoTutteGare"

    'Aggiorno tempo con penalità nella tabella combinata dettaglio
    DoCmd.OpenQuery "cmdAggPenalitaCombinata"

    'accodo atleti da cancellare (esclusi per penalita superiore a 900 minuti)
    DoCmd.OpenQuery "cmdAccodaAtletiEsclusiCombinata2"

    'cancellazione atleti da combinata dettaglio esclusi per penalita superiore a 900 minuti
    DoCmd.OpenQuery "cmdCancAtletiConLimitePenalitaCombinata"

    'Aggiorna tempi gara con penalità squalifiche
    DoCmd.OpenQuery "cmdAggCombinataDettaglioSqualifiche"

    'azzero i tempi per le gare oltre l'ultima impostata
    DoCmd.OpenQuery "cmdAggiornaCombinataUltimaGara"

     'Accodo i record della combinata nella tabella
    DoCmd.OpenQuery "cmdAccodaRisultatiCombinata"

    ' Reset Tabella di Appoggio
    CurrentDb.Execute "Delete * from CodiciAtletaDaCancTemp"

    'Accodo in tabella di appoggio progressivo gare combinata per ordinamento gara da 1 a 4
    CurrentDb.Execute "Delete * from NumGaraCombinata"
    DoCmd.OpenQuery "cmdAccodaProgrammaGareCombinata"
    Call Ordinamento("qryNumGaraCombinata", "NumGaraCombinata", "Ordinamento", 1, "Sesso")

exit_Combinata:
    On Error Resume Next
    'CurrentDb.Execute "Delete * from NumGaraCombinata"
    Exit Sub
error_Combinata:
    GestisciErrore "Combinata"   ' revisione: messaggio + registro + ripristino avvisi (era: MsgBox Err.Description)
    Resume exit_Combinata
End Sub
Sub StampaCombinata(Optional tipoClassifica As Integer = 1)
On Error GoTo error_StampaCombinata
    Dim db As Object
    Dim RisultatiQ As Object
    Dim Risultati As Object
    Dim QdfPunteggi As Object
    Dim Temp As Single
    Dim i As Integer
    Dim x As Integer
    Dim DocName As String
    Dim risposta As Integer
    Dim Sesso As String
    Dim Messaggio As String
    Dim CategoriaTemp As String
    Dim SessoTemp As String
    Dim QdfCalcolaPunteggio As Object
    Dim QdfPariMerito As Object
    Dim RcsPariMerito As Object
    Dim QdfAggPuntiPariMerito As Object
    Dim PunteggioTemp As Single

    DoCmd.SetWarnings False
    DoCmd.Echo False
    Set db = CurrentDb()

    DoCmd.SetWarnings False
    If tipoClassifica = 1 Then
        Set RisultatiQ = db.QueryDefs("QryRisultatiCombinata")
    Else
        Set RisultatiQ = db.QueryDefs("QryRisultatiCombinataAssoluta")
    End If
    RisultatiQ.Parameters("[forms]![ImpostaLocalitàmeeting]![CercaLocalità]") = Forms!ImpostaLocalitàMeeting!CercaLocalità
    Set Risultati = RisultatiQ.OpenRecordset()
    Do Until Risultati.EOF
        SessoTemp = Risultati!Sesso
        Do While Risultati!Sesso = SessoTemp
            CategoriaTemp = Risultati!Categoria
            i = 1
            Temp = 0
            Do While Risultati!Categoria = CategoriaTemp And SessoTemp = Risultati!Sesso
                If Risultati!TempoGara > Temp Then
                    x = i
                    Risultati.Edit
                    Risultati!Piazzamento = x
                    Risultati.Update
                    Temp = Risultati!TempoGara
                Else
                    Risultati.Edit
                    Risultati!Piazzamento = x
                    Risultati.Update
                End If
                i = i + 1
                Risultati.MoveNext
                If Risultati.EOF Then
                    Exit Do
                End If
            Loop
            If Risultati.EOF Then
                Exit Do
            End If
        Loop
        If Risultati.EOF Then
            Exit Do
        End If
    Loop
    RisultatiQ.Close
    Risultati.Close

    DoCmd.Echo False
    DoCmd.SetWarnings False

    If tipoClassifica = 1 Then
        If Forms!LocalitàDati!TipoPunteggio = 2 Then
            DoCmd.OpenQuery "QryCalcolaPunteggioCombinata"

            Set QdfPunteggi = db.QueryDefs("QryCalcolaPunteggio2Combinata")
            QdfPunteggi.Parameters("IdLocalitaImp") = Forms!ImpostaLocalitàMeeting!CercaLocalità
            If Forms!LocalitàDati!PuntiCombinataComePunti Then
                QdfPunteggi.Parameters("TipoAtletaImp") = "M"
                QdfPunteggi.Parameters("PiazzamentoImp") = DMax("Graduatoria", "Punteggi", "Punteggio>0 and IdLocalità = " & Forms!ImpostaLocalitàMeeting!CercaLocalità) + 1
                QdfPunteggi.Parameters("PunteggioImp") = Forms!LocalitàDati!PunteggioMinimoGare
                QdfPunteggi.Execute
                QdfPunteggi.Parameters("TipoAtletaImp") = "A"
                QdfPunteggi.Parameters("PiazzamentoImp") = DMax("Graduatoria", "Punteggi", "Punteggio2>0 and IdLocalità = " & Forms!ImpostaLocalitàMeeting!CercaLocalità) + 1
                QdfPunteggi.Parameters("PunteggioImp") = Forms!LocalitàDati!PunteggioMinimoGare2
                QdfPunteggi.Execute
            Else
                QdfPunteggi.Parameters("TipoAtletaImp") = "M"
                QdfPunteggi.Parameters("PiazzamentoImp") = DMax("Graduatoria", "Punteggi", "PuntiCombinata>0 and IdLocalità = " & Forms!ImpostaLocalitàMeeting!CercaLocalità) + 1
                QdfPunteggi.Parameters("PunteggioImp") = Forms!LocalitàDati!PunteggioMinimoCombinata
                QdfPunteggi.Execute
                QdfPunteggi.Parameters("TipoAtletaImp") = "A"
                QdfPunteggi.Parameters("PiazzamentoImp") = DMax("Graduatoria", "Punteggi", "PuntiCombinata>0 and IdLocalità = " & Forms!ImpostaLocalitàMeeting!CercaLocalità) + 1
                QdfPunteggi.Parameters("PunteggioImp") = Forms!LocalitàDati!PunteggioMinimoCombinata
                QdfPunteggi.Execute
            End If

            Set QdfPariMerito = db.QueryDefs("QryPariMeritoCombinata")
            QdfPariMerito.Parameters("IdLocalitaImp") = Forms!ImpostaLocalitàMeeting!CercaLocalità
            Set RcsPariMerito = QdfPariMerito.OpenRecordset()
            Dim IdTemp As Integer
            Do Until RcsPariMerito.EOF
                IdTemp = RcsPariMerito!IdCombinata
                Do While RcsPariMerito!IdCombinata = IdTemp
                    PunteggioTemp = 0
                    For i = 1 To RcsPariMerito!PariMerito
                        On Error Resume Next
                        If Forms!LocalitàDati!PuntiCombinataComePunti Then
                            If RcsPariMerito!TipoAtleta = "M" Then
                                PunteggioTemp = PunteggioTemp + DLookup("Punteggio", "Punteggi", "IdLocalità = " & Forms!ImpostaLocalitàMeeting!CercaLocalità & " and Graduatoria = " & RcsPariMerito!Piazzamento + i - 1)
                            Else
                                PunteggioTemp = PunteggioTemp + DLookup("Punteggio2", "Punteggi", "IdLocalità = " & Forms!ImpostaLocalitàMeeting!CercaLocalità & " and Graduatoria = " & RcsPariMerito!Piazzamento + i - 1)
                            End If
                        Else
                            PunteggioTemp = PunteggioTemp + DLookup("PuntiCombinata", "Punteggi", "IdLocalità = " & Forms!ImpostaLocalitàMeeting!CercaLocalità & " and Graduatoria = " & RcsPariMerito!Piazzamento + i - 1)
                        End If
                        If Err > 0 Then
                            PunteggioTemp = PunteggioTemp + Forms!LocalitàDati!PunteggioMinimoCombinata
                            On Error GoTo 0
                            Exit For
                        End If
                    Next i
                    Set QdfAggPuntiPariMerito = db.QueryDefs("QCmdAggPuntiPariMeritoCombinata")
                    QdfAggPuntiPariMerito.Parameters("CategoriaImp") = RcsPariMerito!Categoria
                    QdfAggPuntiPariMerito.Parameters("SessoImp") = RcsPariMerito!Sesso
                    QdfAggPuntiPariMerito.Parameters("IdlocalitaImp") = Forms!ImpostaLocalitàMeeting!CercaLocalità
                    QdfAggPuntiPariMerito.Parameters("PiazzamentoImp") = RcsPariMerito!Piazzamento
                    QdfAggPuntiPariMerito.Parameters("PunteggioImp") = Format(PunteggioTemp / RcsPariMerito!PariMerito, "#.00")
                    QdfAggPuntiPariMerito.Parameters("IdImp") = RcsPariMerito!IdCombinata
                    QdfAggPuntiPariMerito.Execute
                    QdfAggPuntiPariMerito.Close
                    RcsPariMerito.MoveNext
                    If RcsPariMerito.EOF Then
                        Exit Do
                    End If
                Loop
            Loop
            If Forms!LocalitàDati!coefficientePunti Then
                DoCmd.SetWarnings False
                CurrentDb.Execute "delete * from Coefficienti"
                If Forms!LocalitàDati!PuntiCombinataComePunti Then
                    DoCmd.OpenQuery "cmdAccodaCoefficienti_combinataComePunti"
                    DoCmd.OpenQuery "QryCalcolaPunteggioCoefficienti_combinataMaster"
                    DoCmd.OpenQuery "QryCalcolaPunteggioCoefficienti_combinataAgonisti"
                Else
                    DoCmd.OpenQuery "cmdAccodaCoefficienti_combinata"
                    DoCmd.OpenQuery "QryCalcolaPunteggioCoefficienti_combinata"
                End If
            End If
        Else
            DoCmd.OpenQuery "cmdAggPunteggioTabellareCombinata"
        End If
    End If
exit_StampaCombinata:
    On Error Resume Next
    DoCmd.Echo True
    Set RisultatiQ = Nothing
    Set Risultati = Nothing
    Set QdfAggPuntiPariMerito = Nothing
    Set QdfPariMerito = Nothing
    Set RcsPariMerito = Nothing
    Exit Sub
error_StampaCombinata:
    GestisciErrore "StampaCombinata"   ' revisione: messaggio + registro + ripristino avvisi (era: MsgBox Err.Description)
    Resume exit_StampaCombinata
End Sub
Function elaboraCombinata(Optional tipoClassifica As Integer = 1)
    Forms!inizio!ClCombinata = tipoClassifica
    Call Combinata
    Call StampaCombinata(tipoClassifica)
    Dim DocName As String
    DocName = "ReportRisultatiCombinata"
    DoCmd.OpenReport DocName, A_PREVIEW
End Function
Function resetCombinata(Optional Avviso As Integer = 0)
    CurrentDb.Execute "delete * from CombinataDettaglio"
    CurrentDb.Execute "DELETE * FROM Combinata WHERE Combinata.IdLocalità=" & Forms!ImpostaLocalitàMeeting!CercaLocalità
    If Avviso = 0 Then
        MsgBox "AGGIORNAMENTO EFFETTUATO", , "Reset Risultati Combinata"
    End If
End Function
Function AggPuntiTabellari(Optional Messaggio As Integer = 0)
    DoCmd.SetWarnings False
    Call AggPuntiTabAgonisti(Messaggio)
    If Messaggio = 1 Then
        'If Forms!Inizio!Comitato = "FIN" Then
            DoCmd.OpenQuery "cmdAggPunteggioTabellareSceltaGare"
            DoCmd.OpenQuery "cmdAggPunteggioTabellareStaffetteSceltaGare"
        'Else
            'DoCmd.OpenQuery "cmdAggPunteggioTabellareSceltaGareNoFin"
            'DoCmd.OpenQuery "cmdAggPunteggioTabellareStaffetteSceltaGareNoFin"
        'End If
    Else
        'If Forms!Inizio!Comitato = "FIN" Then
            DoCmd.OpenQuery "cmdAggPunteggioTabellare"
            DoCmd.OpenQuery "cmdAggPunteggioTabellareStaffette"
        'Else
            'DoCmd.OpenQuery "cmdAggPunteggioTabellareNoFin"
            'DoCmd.OpenQuery "cmdAggPunteggioTabellareStaffetteNoFin"
        'End If
        If Forms!LocalitàDati!LimiteGareClMSocieta <> 100 Then
            Call AzzeraPunteggiClassificaLimiteFisso(1)
        ElseIf Forms!LocalitàDati!Percentualepunteggi <> 100 Then
            Call AzzeraPunteggiClassificaProporzionale(1)
        End If
        If Forms!LocalitàDati!PercentualepunteggiStaff <> 100 Then
            Call AzzeraPunteggiClassificaProporzionaleStaffette(1)
        End If
    End If
    DoCmd.OpenQuery "cmdAggPunteggioTabellareGareSenzaPunti"
    DoCmd.OpenQuery "cmdAggPunteggioTabellareStaffetteFG"
    DoCmd.OpenQuery "cmdAggPunteggioTabellareFG"
    DoCmd.SetWarnings True
    If Messaggio = 0 Then
        MsgBox "AGGIORNAMENTO EFFETTUATO", , "Aggiornamento Punti Tabellari"
    End If
End Function
Function ResetPuntitabellari()
    DoCmd.SetWarnings False
    CurrentDb.Execute "UPDATE MeetingIscrizioni SET MeetingIscrizioni.PuntiTab = 0 WHERE MeetingIscrizioni.IdLocalità=" & Forms!ImpostaLocalitàMeeting!CercaLocalità
    DoCmd.OpenQuery "cmdResetPunteggioTabellareStaffette"
    MsgBox "AGGIORNAMENTO EFFETTUATO", , "Reset Punti Tabellari"
End Function
 Function TopTen(Tipo As Integer)
    Dim db As Object
    Dim RcsTopTen As Object
    Dim x As Integer
    Dim y As Integer
    Dim SessoTemp As String
    Dim Temp As Double
    Dim Percorso As String
    Dim NomeFile As String
    Dim risposta As Integer
    Dim DocName As String

    DoCmd.SetWarnings False
    CurrentDb.Execute "Delete * From TopTen"
    risposta = InputBox("INSERIRE IL TURNO DI RIFERIMENTO, PER LA STAMPA DELLA MIGLIORE PRESTAZIONE DELLA MANIFESTAZIONE INSERIRE 0", "TURNO DI RIFERIMENTO PER MIGLIORI PRESTAZIONI", 0)
    If Not IsNumeric(risposta) Then risposta = 0
    Forms!inizio!TurnoRifTopTen = CInt(risposta)
    If Tipo = 1 Then
        DoCmd.OpenQuery "TopTenM"
        DoCmd.OpenQuery "TopTenF"
    Else
        Call AggPuntiTabAgonisti
        'DoCmd.OpenQuery "cmdResetPuntiTabAgonisti"
        'DoCmd.OpenQuery "QryPunteggioFina"
        DoCmd.OpenQuery "TopTenM_Agonisti"
        DoCmd.OpenQuery "TopTenF_Agonisti"
        DoCmd.OpenQuery "cmdResetPuntiTabAgonisti"
    End If
    Set db = CurrentDb()
    Set RcsTopTen = db.OpenRecordset("QryTopTen")
    Do Until RcsTopTen.EOF
        x = 0
        SessoTemp = RcsTopTen!Sesso
        Temp = 10000
        Do While RcsTopTen!Sesso = SessoTemp
            x = x + 1
            If RcsTopTen!Punteggio < Temp Then
                Temp = RcsTopTen!Punteggio
                y = x
                RcsTopTen.Edit
                RcsTopTen!Piazzamento = y
                RcsTopTen.Update
                RcsTopTen.MoveNext
            Else
                RcsTopTen.Edit
                RcsTopTen!Piazzamento = y
                RcsTopTen.Update
                RcsTopTen.MoveNext
            End If
            If RcsTopTen.EOF Then
                Exit Do
            End If
        Loop
    Loop
    DoCmd.SetWarnings True
    NomeFile = Replace(Forms!LocalitàDati!Località, ".", "")
    NomeFile = Replace(NomeFile, "'", "")
    NomeFile = Replace(NomeFile, " ", "")
    NomeFile = Replace(NomeFile, """", "")
    NomeFile = Replace(NomeFile, "/", "-")
    NomeFile = Replace(NomeFile, "\", "-")
    NomeFile = NomeFile & "_TopTen.doc"
    Percorso = PercorsoDatabase & "AppoggioFile\"
    If Dir(Percorso, vbDirectory) = "" Then
        MkDir (Percorso)
    End If
    NomeFile = Percorso & NomeFile
    DocName = "TopTen"
    risposta = StampaSuFile(DocName, NomeFile)
    DoCmd.OpenReport DocName, A_PREVIEW, , , , Tipo
End Function
Function StampaAtletiSenzaCodice()
    Dim Scheda1 As Form
    On Error Resume Next
    Set Scheda1 = Screen.ActiveForm
    If Err = 0 Then
        Scheda1.Visible = False
    End If
    DoCmd.OpenReport "AtletiSenzaCodice", acViewPreview
End Function
Function EstrazioneAtleti()
    Dim RcsIscritti As Object
    Set RcsIscritti = CreateObject("ADODB.Recordset")   ' late binding (era: As New ADODB.Recordset)
    Dim AtletiSelezionati As Integer
    Dim k As Integer
    Dim NomeFileEsportato As String
    Dim risposta As Integer
    Dim TestoMessaggio As String
    Dim Estrazione()

    'DoCmd.OpenQuery "z_cmdAccodaAtletiIscritti"
    'RcsIscritti.Open "z_AtletiPresenti", CurrentProject.Connection, adOpenKeyset, adLockOptimistic
    'AtletiSelezionati = RcsIscritti.RecordCount
    'Estrazione = RandomNumbers(AtletiSelezionati, 1, AtletiSelezionati, True)
    'K = 0
    'Do Until RcsIscritti.EOF
        'RcsIscritti!Ordine = Estrazione(K)
        'K = K + 1
        'RcsIscritti.MoveNext
    'Loop
    'RcsIscritti.Close
    'NomeFileEsportato = EsportaExcel("z_Estratti")
    'If NomeFileEsportato <> "" Then
        'TestoMessaggio = "ESPORTAZIONE TERMINATA CORRETTAMENTE. IL FILE E' STATO SALVATO NELLA SEGUENTE POSIZIONE: " & vbCrLf & vbCrLf & _
        'Format(NomeFileEsportato, ">") & vbCrLf & vbCrLf & "Vuoi aprire Excel per visualizzare l'esportazione?"
        'risposta = MsgBox(TestoMessaggio, vbInformation + vbYesNo + vbDefaultButton1, "Avviso")
        'If risposta = vbYes Then
            'MyShell Chr$(34) & NomeFileEsportato & Chr$(34), 1, 0
        'End If
    'Else
        'TestoMessaggio = "ESPORTAZIONE TERMINATA CON ERRORI. RIPETERE IL TRASFERIMENTO."
        'risposta = MsgBox(TestoMessaggio, vbCritical, "ERRORE ESPORTAZIONE")
    'End If
End Function
Function EsportaMeeting(Optional soloDefinizione As Integer = 0)
On Error GoTo Err_Cerca_Click
    DoCmd.Hourglass True
    Dim NomeFile As String
    Dim NomeFileZip As String
    Dim NomeFileModello As String
    Dim rcs As Object
    Set rcs = CreateObject("ADODB.Recordset")   ' late binding (era: As New ADODB.Recordset)
    Dim VarTabella As Variant
    Dim sqlTxt As String
    Dim risposta As String
    Dim Messaggio As String
    Dim TipoDefinizione
    Dim idMeeting As Long, dbScambio As Object, filtroAtleti As String
    DoCmd.SetWarnings False

    TipoDefinizione = InputBox("INSERIRE IL TIPO DI ESPORTAZIONE:" & vbCrLf & vbCrLf & "0 - ESPORTAZIONE COMPLETA" & vbCrLf & "1 - PER SOLA DEFINZIONE", "Tipo di esportazione", 1)

    If IsNumeric(TipoDefinizione) Then
        If TipoDefinizione > 0 Then
            TipoDefinizione = 1
        Else
            TipoDefinizione = 0
        End If
    Else
        MsgBox "Annullamento o Turno inserito non valido", vbExclamation + vbOKOnly, "Input non valido"
        GoTo Exit_Cerca_Click
    End If

    soloDefinizione = TipoDefinizione
    NomeFileZip = PercorsoDatabase & "AppoggioFile\EspMeetingMaster.zip"
    NomeFile = PercorsoDatabase & "AppoggioFile\EspMeetingMaster.mdb"
    NomeFileModello = PercorsoDatabase & "EspMeetingMaster_ori.mdb"
    FileCopy NomeFileModello, NomeFile
    Call CollegaTabelleEsportaMeeting(NomeFile)
    Set dbScambio = CurrentDb
    idMeeting = CLng(Forms!ImpostaLocalitàMeeting!CercaLocalità)

On Error Resume Next
    'esporta Località
    CurrentDb.Execute "INSERT INTO LocalitàEsp SELECT Località.* FROM Località WHERE IdLocalità = " & Forms!ImpostaLocalitàMeeting!CercaLocalità
    'esporta LocalitàTurni
    CurrentDb.Execute ("INSERT INTO LocalitàTurniEsp SELECT LocalitàTurni.* FROM LocalitàTurni")
    'esporta GareLocalità
    CurrentDb.Execute "INSERT INTO GareLocalitàEsp SELECT GareLocalità.* FROM GareLocalità WHERE IdLocalità = " & Forms!ImpostaLocalitàMeeting!CercaLocalità
    'esporta QuotaPerGara
    CurrentDb.Execute "INSERT INTO QuotaPerGaraEsp SELECT QuotaPerGara.* FROM QuotaPerGara WHERE IdLocalità = " & Forms!ImpostaLocalitàMeeting!CercaLocalità

    'esporta Punteggi
    CurrentDb.Execute "INSERT INTO PunteggiEsp SELECT Punteggi.* FROM Punteggi WHERE IdLocalità = " & Forms!ImpostaLocalitàMeeting!CercaLocalità
    'esporta PunteggiStaffette
    CurrentDb.Execute "INSERT INTO PunteggiStaffetteEsp SELECT PunteggiStaffette.* FROM PunteggiStaffette WHERE IdLocalità = " & Forms!ImpostaLocalitàMeeting!CercaLocalità

    If soloDefinizione = 0 Then
        On Error GoTo Err_Cerca_Click
        filtroAtleti = "EXISTS (SELECT 1 FROM MeetingIscritti AS I WHERE I.CodiceAtleta=MeetingAtleti.CodiceAtleta AND I.IdLocalità=" & idMeeting & ")" & _
            " OR EXISTS (SELECT 1 FROM Staffette AS S INNER JOIN [GareLocalità] AS G ON S.IdGaraLocalità=G.IdGaraLocalità" & _
            " WHERE G.IdLocalità=" & idMeeting & " AND MeetingAtleti.CodiceAtleta IN (S.CodiceAtleta1,S.CodiceAtleta2,S.CodiceAtleta3,S.CodiceAtleta4))"
        AccodaScambioIscrizioni dbScambio, "SocietàEsp", "Società", _
            " WHERE EXISTS (SELECT 1 FROM MeetingAtleti WHERE MeetingAtleti.CodSocietà=[Società].CodSocietà AND (" & filtroAtleti & "))" & _
            " OR EXISTS (SELECT 1 FROM Staffette AS S INNER JOIN [GareLocalità] AS G ON S.IdGaraLocalità=G.IdGaraLocalità" & _
            " WHERE G.IdLocalità=" & idMeeting & " AND S.CodSocietà=[Società].CodSocietà)"
        dbScambio.Execute "UPDATE SocietàEsp SET CodSocietàOld=CodSocietà", DbFailOnError
        AccodaScambioIscrizioni dbScambio, "MeetingAtletiEsp", "MeetingAtleti", " WHERE " & filtroAtleti
        dbScambio.Execute "UPDATE MeetingAtletiEsp SET CodiceAtletaOld=CodiceAtleta", DbFailOnError
        dbScambio.Execute "INSERT INTO MeetingIscrittiEsp SELECT * FROM MeetingIscritti WHERE IdLocalità=" & idMeeting, DbFailOnError
        AccodaScambioIscrizioni dbScambio, "MeetingIscrizioniEsp", "MeetingIscrizioni", " WHERE IdLocalità=" & idMeeting
        dbScambio.Execute "UPDATE MeetingIscrizioniEsp SET IdGaraStoria=0", DbFailOnError
        AccodaScambioIscrizioni dbScambio, "StaffetteEsp", "Staffette", _
            " WHERE IdGaraLocalità IN (SELECT IdGaraLocalità FROM GareLocalità WHERE IdLocalità=" & idMeeting & ")"
        On Error Resume Next
        'esporta IdGaraLocalità
        CurrentDb.Execute "INSERT INTO IdGaraLocalitàEsp SELECT IdGaraLocalità.* FROM IdGaraLocalità WHERE IdLocalità = " & Forms!ImpostaLocalitàMeeting!CercaLocalità
        'esporta StaffettaAtletiIscritti
        CurrentDb.Execute "INSERT INTO StaffettaAtletiIscrittiEsp SELECT StaffettaAtletiIscritti.* FROM StaffettaAtletiIscritti INNER JOIN GareLocalità ON StaffettaAtletiIscritti.IdgaraLocalità = GareLocalità.IdGaraLocalità WHERE GareLocalità.IdLocalità=" & Forms!ImpostaLocalitàMeeting!CercaLocalità
        'esporta Passaggi
        CurrentDb.Execute "INSERT INTO PassaggiEsp SELECT Passaggi.* FROM Passaggi INNER JOIN GareLocalità ON Passaggi.IdGaraLocalità = GareLocalità.IdGaraLocalità WHERE GareLocalità.IdLocalità=" & Forms!ImpostaLocalitàMeeting!CercaLocalità
    End If
    On Error GoTo Err_Cerca_Click

    Call SCollegaTabelleEsportaMeeting(NomeFile)

    On Error GoTo 0
    On Error GoTo Err_Cerca_Click
    PTEsportaArchivio NomeFile, CLng(Forms!ImpostaLocalitàMeeting!CercaLocalità)
    On Error GoTo 0
    DBEngine.CompactDatabase NomeFile, PercorsoDatabase & "Temp.mdb"
    Kill NomeFile
    'Name PercorsoDatabase & "Temp.mdb" As NomeFile
    risposta = CreaZip(NomeFileZip, PercorsoDatabase & "Temp.mdb")
    If risposta = "" Then
        Messaggio = "CREAZIONE FILE TERMINATA CORRETTAMENTE" & vbCrLf & vbCrLf
        Messaggio = Messaggio & "il file dati esportato si trova nel seguente percorso:" & vbCrLf & vbCrLf
        Messaggio = Messaggio & Format(NomeFileZip, ">")
        MsgBox Messaggio, vbInformation, "Trasferimento Terminato"
    Else
        Messaggio = "LA PROCEDURA DI CREAZIONE FILE E' TERMINATA CON IL SEGUENTE ERRORE" & vbCrLf & vbCrLf
        Messaggio = Messaggio & risposta
        Messaggio = Messaggio & Format(NomeFileZip, ">")
        MsgBox Messaggio, vbInformation, "ERRORE NELLA CREAZIONE DEL FILE"
    End If
Exit_Cerca_Click:
    On Error Resume Next
    Kill PercorsoDatabase & "Temp.mdb"
    DoCmd.Hourglass False
    DoCmd.SetWarnings True
    Exit Function
Err_Cerca_Click:
    DoCmd.SetWarnings True
    RegistraEvento "Nuoto.EsportaMeeting", "Errore " & Err.Number & ": " & Err.Description   ' rev. 18/12/2026
    MsgBox Err.Description
    Call SCollegaTabelleEsportaMeeting(NomeFile)
    Resume Exit_Cerca_Click

End Function
Sub CollegaTabelleEsportaMeeting(NomeFileDati As String)
    Dim rcsTabelle As Object
    Set rcsTabelle = CreateObject("ADODB.Recordset")   ' late binding (era: As New ADODB.Recordset)

    rcsTabelle.Open "TabelleEsportaMeeting", CurrentProject.Connection
    Do Until rcsTabelle.EOF
        On Error Resume Next
        CurrentDb.TableDefs.Delete (rcsTabelle!NomeTabellaEsp)
        ConnectOutput CurrentDb, rcsTabelle!NomeTabellaEsp, _
        ";DATABASE=" & NomeFileDati, _
        rcsTabelle!nomeTabella
        rcsTabelle.MoveNext
    Loop
End Sub
Sub SCollegaTabelleEsportaMeeting(NomeFileDati As String)
    Dim rcsTabelle As Object
    Set rcsTabelle = CreateObject("ADODB.Recordset")   ' late binding (era: As New ADODB.Recordset)
    rcsTabelle.Open "TabelleEsportaMeeting", CurrentProject.Connection
    Do Until rcsTabelle.EOF
        On Error Resume Next
        CurrentDb.TableDefs.Delete (rcsTabelle!NomeTabellaEsp)
        rcsTabelle.MoveNext
    Loop
End Sub
Function ProgrammaSocieta()
    DoCmd.OpenReport "IscrizioniPerSocietà", A_PREVIEW
End Function
Function ApriForm(ByVal NomeForm As String, Optional ByVal chiamante As String = "", Optional ByVal NascondiNo As Boolean = False, Optional ByVal FoglioDati As Boolean = False)
    On Error Resume Next
    Dim Scheda1 As Form
    Set Scheda1 = Screen.ActiveForm
    If Err > 0 Then
        If Not FoglioDati Then
            DoCmd.OpenForm NomeForm
        Else
            DoCmd.OpenForm NomeForm, acFormDS
        End If
    Else
        If chiamante <> "" Then
            If Not FoglioDati Then
                DoCmd.OpenForm NomeForm, , , , , , chiamante
            Else
                DoCmd.OpenForm NomeForm, acFormDS, , , , , chiamante
            End If
        Else
            If Not FoglioDati Then
                DoCmd.OpenForm NomeForm, , , , , , Scheda1.Name
            Else
                DoCmd.OpenForm NomeForm, acFormDS, , , , , Scheda1.Name
            End If
        End If
        If Not NascondiNo Then
            Scheda1.Visible = False
        End If
    End If
End Function
Function CancellaIscrizioniGara()
    Dim risposta As Integer
    Beep
    risposta = MsgBox("Attenzione!!!" & vbCrLf & "Saranno eliminate tutte le iscrizioni gara." & vbCr & vbLf & "Premere 'OK' per confermare o 'Annulla' per annullare il comando", vbExclamation + vbOKCancel + vbDefaultButton2, "Cancellazione Iscrizioni")
    If risposta = vbOK Then
        CurrentDb.Execute "DELETE MeetingIscritti.* FROM MeetingIscritti WHERE MeetingIscritti.IdLocalità = " & Forms!ImpostaLocalitàMeeting!CercaLocalità
        CurrentDb.Execute "UPDATE Località SET Località.Progressivogare = 0 WHERE Località.IdLocalità = " & Forms!ImpostaLocalitàMeeting!CercaLocalità
        CurrentDb.Execute "DELETE Staffette.* FROM GareLocalità INNER JOIN Staffette ON GareLocalità.IdgaraLocalità = Staffette.IdGaraLocalità WHERE GareLocalità.IdLocalità = " & Forms!ImpostaLocalitàMeeting!CercaLocalità
        CurrentDb.Execute "UPDATE Località SET Località.ProgressivoStaffette = 0 WHERE Località.IdLocalità = " & Forms!ImpostaLocalitàMeeting!CercaLocalità
    End If
End Function
Function RielaboraRegistrazione(Optional modo As Integer = 0)
    Dim rispostaGare As Integer
    Dim rispostaStaffette As Integer
    If modo = 0 Then
        rispostaGare = RielaboraProgressivoGare()
        rispostaStaffette = RielaboraProgressivoStaffette()
        If Not rispostaGare Then
            MsgBox "ERRORE NELLA RIELABORAZIONE REGISTRAZIONE GARE", vbInformation, "ERRORE REGISTRAZIONE GARE"
        End If
        If Not rispostaStaffette Then
            MsgBox "ERRORE NELLA RIELABORAZIONE REGISTRAZIONE STAFFETTE", vbInformation, "ERRORE REGISTRAZIONE STAFFETTE"
        End If
    ElseIf modo = 1 Then
        rispostaGare = RielaboraProgressivoGare()
        If Not rispostaGare Then
            MsgBox "ERRORE NELLA RIELABORAZIONE REGISTRAZIONE GARE", vbInformation, "ERRORE REGISTRAZIONE GARE"
        End If
    ElseIf modo = 2 Then
        rispostaStaffette = RielaboraProgressivoStaffette()
        If Not rispostaStaffette Then
            MsgBox "ERRORE NELLA RIELABORAZIONE REGISTRAZIONE STAFFETTE", vbInformation, "ERRORE REGISTRAZIONE STAFFETTE"
        End If
    End If
End Function
Function RielaboraProgressivoGare() As Boolean
    Dim rcs As Object
    Set rcs = CreateObject("ADODB.Recordset")   ' late binding (era: As New ADODB.Recordset)
    Dim sqlTxt As String
    Dim i As Integer

On Error GoTo err_RielaboraProgressivoGare
    sqlTxt = "SELECT MeetingIscrizioni.Registrazione FROM MeetingIscrizioni "
    sqlTxt = sqlTxt & "WHERE MeetingIscrizioni.IdLocalità=" & Forms!ImpostaLocalitàMeeting!CercaLocalità & " ORDER BY MeetingIscrizioni.Registrazione"
    rcs.Open sqlTxt, CurrentProject.Connection, adOpenKeyset, adLockOptimistic
    Do Until rcs.EOF
        i = i + 1
        rcs!Registrazione = i
        rcs.Update
        rcs.MoveNext
    Loop
    MsgBox "RIELABORAZIONE REGISTRAZIONE GARE EFFETTUATA", vbInformation, "REGISTRAZIONE GARE AGGIORNATA"
exit_RielaboraProgressivoGare:
    On Error Resume Next
    rcs.Close
    Set rcs = Nothing
    If Err = 0 Then
        Forms!LocalitàDati!ProgressivoGare = i
        RielaboraProgressivoGare = True
    Else
        RielaboraProgressivoGare = False
    End If
    Exit Function
err_RielaboraProgressivoGare:
    GestisciErrore "RielaboraProgressivoGare"   ' revisione: messaggio + registro + ripristino avvisi (era: MsgBox Err.Description)
    Resume exit_RielaboraProgressivoGare
End Function
Function RielaboraProgressivoStaffette() As Boolean
    Dim rcs As Object
    Set rcs = CreateObject("ADODB.Recordset")   ' late binding (era: As New ADODB.Recordset)
    Dim sqlTxt As String
    Dim i As Integer

On Error GoTo err_RielaboraProgressivoStaffette

    sqlTxt = "SELECT Staffette.Registrazione FROM DescCategorie INNER JOIN (GareLocalità INNER JOIN Staffette ON GareLocalità.IdgaraLocalità = Staffette.IdGaraLocalità) ON DescCategorie.Categoria = Staffette.CategoriaStaffetta "
    sqlTxt = sqlTxt & "WHERE GareLocalità.IdLocalità = " & Forms!ImpostaLocalitàMeeting!CercaLocalità
    sqlTxt = sqlTxt & " ORDER BY GareLocalità.Turno, GareLocalità.GaraNum, DescCategorie.Ordinamento, IIf([min]=0 And [sec]=0,0,1), Format([Min],'00') & '.' & Format([Sec],'00') & '.' & Format([Cent],'00') DESC , Staffette.Registrazione"
    rcs.Open sqlTxt, CurrentProject.Connection, adOpenKeyset, adLockOptimistic
    Do Until rcs.EOF
        i = i + 1
        rcs!Registrazione = i
        rcs.Update
        rcs.MoveNext
    Loop
    MsgBox "RIELABORAZIONE REGISTRAZIONE STAFFETTE EFFETTUATA", vbInformation, "REGISTRAZIONE STAFFETTE AGGIORNATA"
exit_RielaboraProgressivoStaffette:
    On Error Resume Next
    rcs.Close
    Set rcs = Nothing
    If Err = 0 Then
        Forms!LocalitàDati!ProgressivoStaffette = i
        RielaboraProgressivoStaffette = True
    Else
        RielaboraProgressivoStaffette = False
    End If
    Exit Function
err_RielaboraProgressivoStaffette:
    GestisciErrore "RielaboraProgressivoStaffette"   ' revisione: messaggio + registro + ripristino avvisi (era: MsgBox Err.Description)
    Resume exit_RielaboraProgressivoStaffette
End Function
Function AggAccentoAtleti(Optional tabella As String = "MeetingAtleti", Optional nomeCampo As String = "Atleta")
    CurrentDb.Execute "UPDATE " & tabella & " SET " & tabella & "." & nomeCampo & " = Replace([" & tabella & "]![" & nomeCampo & "],""ò"",""o'"")"
    CurrentDb.Execute "UPDATE " & tabella & " SET " & tabella & "." & nomeCampo & " = Replace([" & tabella & "]![" & nomeCampo & "],""ù"",""u'"")"
    CurrentDb.Execute "UPDATE " & tabella & " SET " & tabella & "." & nomeCampo & " = Replace([" & tabella & "]![" & nomeCampo & "],""à"",""a'"")"
    CurrentDb.Execute "UPDATE " & tabella & " SET " & tabella & "." & nomeCampo & " = Replace([" & tabella & "]![" & nomeCampo & "],""è"",""e'"")"
    CurrentDb.Execute "UPDATE " & tabella & " SET " & tabella & "." & nomeCampo & " = Replace([" & tabella & "]![" & nomeCampo & "],""é"",""e'"")"
    CurrentDb.Execute "UPDATE " & tabella & " SET " & tabella & "." & nomeCampo & " = Replace([" & tabella & "]![" & nomeCampo & "],""ì"",""i'"")"
    If tabella = "MeetingAtleti" Then
        CurrentDb.Execute "UPDATE MeetingAtleti SET MeetingAtleti.Atleta = strconv([Atleta],3)"
        CurrentDb.Execute "UPDATE MeetingAtleti SET MeetingAtleti.cognome = strconv([cognome],1)"
        CurrentDb.Execute "UPDATE MeetingAtleti SET MeetingAtleti.nome = strconv([nome],1)"
    End If
End Function
Function AggAccentoStringa(strValore As String)
    AggAccentoStringa = Replace(strValore, "ò", "o'")
    AggAccentoStringa = Replace(strValore, "à", "a'")
    AggAccentoStringa = Replace(strValore, "é", "e'")
    AggAccentoStringa = Replace(strValore, "è", "e'")
    AggAccentoStringa = Replace(strValore, "ù", "u'")
    AggAccentoStringa = Replace(strValore, "ì", "i'")
End Function
Function ErroriImportazioneMeeting()
    If DCount("atleta", "ScartiIM") > 0 Then
        Dim DocName As String
        DocName = "ScartiIM"
        DoCmd.OpenReport DocName, A_PREVIEW
    Else
        Beep
        MsgBox "NON SONO PRESENTI SCARTI DA ANALIZZARE", vbInformation + vbOKOnly, "Nessuna iscrizione scartata"
    End If
End Function
Function ImportaMeeting()
    On Error Resume Next
    Dim Scheda1 As Form
    Set Scheda1 = Screen.ActiveForm
    If Err > 0 Then
        DoCmd.OpenForm "ImportaMeetingMaster"
    Else
        Scheda1.Visible = False
        DoCmd.OpenForm "ImportaMeetingMaster", , , , , , Scheda1.Name
    End If
End Function
Function PrevisioneTempi_old()
    Dim risposta As Integer
    Dim NomeFile As String
    Dim NomeFileModello As String
    Dim Percorso As String
    Dim NomeTab As String
    Dim rcsTurni As Object
    Set rcsTurni = CreateObject("ADODB.Recordset")   ' late binding (era: As New ADODB.Recordset)
    Dim sqlTxt As String
    Dim rcs As Object
    Set rcs = CreateObject("ADODB.Recordset")   ' late binding (era: As New ADODB.Recordset)
    Dim Progressivo As Single
    Dim cmd As Object
    Set cmd = CreateObject("ADODB.Command")   ' late binding (era: As New ADODB.Command)
    Dim conn As Object
    Set conn = CreateObject("ADODB.Connection")   ' late binding (era: As New ADODB.Connection)

    Set conn = CurrentProject.Connection
    DoCmd.SetWarnings False
    Percorso = PercorsoDatabase & "AppoggioFile\"
    NomeFile = Replace(Forms!LocalitàDati!Località, ".", "")
    NomeFile = Replace(NomeFile, "'", "")
    NomeFile = Replace(NomeFile, " ", "")
    NomeFile = Replace(NomeFile, """", "")
    NomeFile = Replace(NomeFile, "/", "-")
    NomeFile = Replace(NomeFile, "\", "-")
    NomeFile = Percorso & Format(NomeFile, ">") & "_TempiGara.xls"
    On Error GoTo err_PrevisioneTempi_fileAperto
    If Dir(NomeFile) <> "" Then
        Kill NomeFile
    End If
    NomeFileModello = PercorsoDatabase & "modelli\" & "TempiGara.xls"
    FileCopy NomeFileModello, NomeFile
    rcsTurni.Open "SELECT LocalitàTurni.Turno, LocalitàTurni.InizioGare FROM LocalitàTurni WHERE LocalitàTurni.IdLocalità=" & Forms!LocalitàDati!IdLocalità, CurrentProject.Connection
    Do Until rcsTurni.EOF
        Progressivo = 0
        Set conn = CurrentProject.Connection
        NomeTab = "T" & rcsTurni!Turno
        sqlTxt = "SELECT qryCalcoloTempiPerGara.N_G, qryCalcoloTempiPerGara.Gara, qryCalcoloTempiPerGara.Sesso, qryCalcoloTempiPerGara.TMedio, qryCalcoloTempiPerGara.Intervallo, qryCalcoloTempiPerGara.Batterie,qryCalcoloTempiPerGara.[Ora Inizio] INTO " & NomeTab
        sqlTxt = sqlTxt & " FROM qryCalcoloTempiPerGara"
        cmd.CommandText = sqlTxt
        cmd.Name = "Tempi"
        cmd.ActiveConnection = conn
        conn.Tempi Forms!ImpostaLocalitàMeeting!CercaLocalità, rcsTurni!Turno
        conn.Close
        DoCmd.TransferSpreadsheet acExport, acSpreadsheetTypeExcel9, NomeTab, NomeFile
        DoCmd.DeleteObject acTable, NomeTab
        rcsTurni.MoveNext
    Loop
    MsgBox "Attenzione!!!. La previsione dei tempi gara è stata salvata all'interno della seguente percorso" & PercorsoDatabase & "AppoggioFile\...", vbInformation + vbOKOnly, "Percorso di salvataggio"
    MyShell Chr$(34) & NomeFile & Chr$(34), 1, 0
exit_PrevisioneTempi:
    On Error Resume Next
    rcsTurni.Close
    Set rcsTurni = Nothing
    rcs.Close
    Set rcs = Nothing
    DoCmd.DeleteObject acTable, NomeTab
    Exit Function
err_PrevisioneTempi_fileAperto:
    MsgBox "ATTENZIONE!!!" & vbCrLf & vbCrLf & "Probabilmente il file di excel risulta già aperto" _
    & vbCrLf & "CHIUDERE IL FILE PRIMA DELLA NUOVA ESPORTAZIONE", vbInformation + vbOKOnly, "File Aperto"
    Resume exit_PrevisioneTempi
End Function
Public Function PrevisioneTempi() As Boolean
    Dim IdManifestazione As Long
    On Error GoTo Fallita
    IdManifestazione = Nz(Forms!LocalitàDati!IdLocalità, 0)
    PrevisioneTempi = EsportaPrevisioneTempi(PercorsoDatabase, IdManifestazione, _
        Nz(Forms!LocalitàDati!Località, ""))
    Exit Function

Fallita:
    RegistraEvento "Nuoto.PrevisioneTempi", "Errore " & Err.Number & ": " & Err.Description   ' rev. 18/12/2026
    MsgBox Err.Description, vbExclamation, "Previsione Tempi Gara"
End Function
Function StampaRecordManifestazione()
    Dim DocName As String
    CurrentDb.Execute "delete * from TempiRecordTemp"
    DoCmd.SetWarnings False
    DoCmd.OpenQuery "cmdTempiRecordAggIdRecordInGare"
    DoCmd.OpenQuery "cmdTempiRecordResetPrimatoInGare"
    DoCmd.OpenQuery "cmdTempiRecordAccodaPrimatoInGareTemp"
    DoCmd.OpenQuery "cmdTempiRecordAggPrimatoInGareTot"
    CurrentDb.Execute "delete * from TempiRecordTemp"
    DocName = "PrimatiPerLocalità"
    DoCmd.OpenReport DocName, acViewPreview
End Function
Sub GraduatoriaVeterani(IdGara As Long)
    Dim db As Object
    Dim qdfVeteraniReset As Object
    Dim QdfVeterani As Object
    Dim RcsVeterani As Object
    Dim SessoTemp As String
    Dim i As Integer
    Dim x As Integer
    Dim Temp As Integer
    Dim CategoriaTemp As String

    DoCmd.SetWarnings False
    'DoCmd.OpenQuery "QCmdResetVeterani"

    Set db = CurrentDb()
    Set qdfVeteraniReset = db.QueryDefs("QcmdResetVeterani")
    qdfVeteraniReset.Parameters("[IdGaraDef]") = IdGara
    qdfVeteraniReset.Execute
    Set QdfVeterani = db.QueryDefs("QryVeterani2")
    QdfVeterani.Parameters("[Forms]![RisultatiConRegistrazione]![IdGaraLocalità]") = IdGara
    Set RcsVeterani = QdfVeterani.OpenRecordset()
    Do Until RcsVeterani.EOF
        SessoTemp = RcsVeterani!Sesso
        i = 1
        Temp = 0
        Do While RcsVeterani!Sesso = SessoTemp
            CategoriaTemp = RcsVeterani!Categoria
            i = 1
            Temp = 0
            Do While RcsVeterani!Categoria = CategoriaTemp
                If RcsVeterani!TempoGara > Temp Then
                    x = i
                    RcsVeterani.Edit
                    RcsVeterani!PiazzamentoVeterani = x
                    RcsVeterani.Update
                    Temp = RcsVeterani!TempoGara
                Else
                    RcsVeterani.Edit
                    RcsVeterani!PiazzamentoVeterani = x
                    RcsVeterani.Update
                End If
                i = i + 1
                RcsVeterani.MoveNext
                If RcsVeterani.EOF Then
                    Exit Do
                End If
            Loop
            If RcsVeterani.EOF Then
                Exit Do
            End If
        Loop
        If RcsVeterani.EOF Then
            Exit Do
        End If
    Loop
    qdfVeteraniReset.Close
    QdfVeterani.Close
    RcsVeterani.Close
End Sub
Function ClassificaVeterani()
    Dim DocName As String
    Dim criteri As String
    criteri = "veterano=-1"
    'If Forms!LocalitàDati!ClassificaVeterani Then
        If DCount("codiceAtleta", "qryveterani") > 0 Then
            DocName = "RisultatiVeterani"
            'DocName = "RisultatiVeteraniTot"
            DoCmd.OpenReport DocName, A_PREVIEW
        Else
            MsgBox "ATTENZIONE!!!" & vbCrLf & vbCrLf & "Nessun risultato valido per la classifica selezionata", vbInformation, "Report non stampabile"
        End If
    'End If
End Function
Function CambiaAccento(Nome As String)
    Dim NomeCorretto As String
    NomeCorretto = Replace(Nome, "ò", "o'")
    NomeCorretto = Replace(NomeCorretto, "ù", "u'")
    NomeCorretto = Replace(NomeCorretto, "ì", "i'")
    NomeCorretto = Replace(NomeCorretto, "à", "a'")
    NomeCorretto = Replace(NomeCorretto, "è", "e'")
    NomeCorretto = Replace(NomeCorretto, "é", "e'")
    CambiaAccento = NomeCorretto
End Function
Function correggiCognomeNullo()
    Call SeparaCognomeNome("qryCognomeNullo")
    CurrentProject.Connection.cmdAggFormatoNomi
End Function
Function AggFuoriGaraRegionali()
    Dim risposta As Integer
    If Forms!LocalitàDati!TipoCampionato = 2 Then
        DoCmd.OpenQuery "cmdAggFuoriGaraRegionali"
    Else
        DoCmd.OpenQuery "cmdAggFuoriGaraRegionaliReset"
    End If
    DoCmd.OpenQuery "cmdAggFuoriGara"
    risposta = AggPuntiTabellari(1)
End Function
Sub classificaSocietaSenzaFiltroGare(Turno, Optional SenzaStaffette As Boolean = False, Optional TipoClassificaSocieta As String = "", Optional Punteggio As Integer = 1)
On Error GoTo err_classificaSocietaSenzaFiltroGare
    Dim QdfAccodaClassifica As Object
    Dim qdfAccodaNumGare As Object

    Call RisultatiAppoggio(SenzaStaffette, Punteggio, TipoClassificaSocieta) 'Assegno ordine progressivo ai risultati individuali per società
    If TipoClassificaSocieta = "performance" Then
        Call ClassificaSocietaPerformance(Turno, SenzaStaffette) 'assegno i punteggi tabellari e filtro per limite risultati
    End If
    Set QdfAccodaClassifica = CurrentDb.QueryDefs("QCmdClassificaSocietà")
    QdfAccodaClassifica.Parameters("TurnoImp") = CInt(Turno)
    'QdfAccodaClassifica.Parameters("Forms!ImpostaLocalitàmeeting!SenzaStaffette") = Forms!ImpostaLocalitàMeeting!SenzaStaffette
    QdfAccodaClassifica.Parameters("[Forms]![LocalitàDati]![TipoCampionato]") = Forms!LocalitàDati!TipoCampionato
    'If punteggio = 1 Then
        'QdfAccodaClassifica.Parameters("TipoAtletiImp") = "M"
    'Else
        'QdfAccodaClassifica.Parameters("TipoAtletiImp") = "A"
    'End If
    QdfAccodaClassifica.Execute
    If Punteggio = 2 Then
        DoCmd.OpenQuery "cmdAggIdFasciaAgonisti"
    End If

    If Forms!inizio!Comitato = "Uisp" Then
        If Forms!LocalitàDati!PunteggioFasce = 0 Or TipoClassificaSocieta = "performance" Then 'If Forms!LocalitàDati!TipoCampionato <> 1 Or TipoClassificaSocieta = "performance" Then
            CurrentDb.Execute "UPDATE ClassificaSocietà SET ClassificaSocietà.IdFascia = 0 WHERE ClassificaSocietà.IdLocalità = " & [Forms]![ImpostaLocalitàMeeting]![CercaLocalità]
        End If
    Else
        If Forms!LocalitàDati!PunteggioFasce = 0 Or TipoClassificaSocieta = "performance" Then
            CurrentDb.Execute "UPDATE ClassificaSocietà SET ClassificaSocietà.IdFascia = 0 WHERE ClassificaSocietà.IdLocalità = " & [Forms]![ImpostaLocalitàMeeting]![CercaLocalità]
        End If
    End If

    CurrentDb.Execute "delete * from NumGarePerMedia"
    'If Punteggio = 1 Then
        Set qdfAccodaNumGare = CurrentDb.QueryDefs("cmdAccodaNumGarePerMedia")
        qdfAccodaNumGare.Parameters("LocalitaImp") = Forms!ImpostaLocalitàMeeting!CercaLocalità
        qdfAccodaNumGare.Parameters("TurnoImp") = Turno
        qdfAccodaNumGare.Execute
        DoCmd.OpenQuery "cmdAggNumgarePerMedia"
    'End If

exit_classificaSocietaSenzaFiltroGare:
    On Error Resume Next
    CurrentDb.Execute "delete * from NumGarePerMedia"
    CurrentDb.Execute "delete * from RisultatiSocietaAppoggio"
    Set QdfAccodaClassifica = Nothing
    Set qdfAccodaNumGare = Nothing
    Exit Sub
err_classificaSocietaSenzaFiltroGare:
    GestisciErrore "classificaSocietaSenzaFiltroGare"   ' revisione: messaggio + registro + ripristino avvisi (era: MsgBox Err.Description)
    Resume exit_classificaSocietaSenzaFiltroGare
End Sub
Sub classificaSocietaConFiltroGare(Turno, Optional Sesso = 0, Optional NumGareM = 1000, Optional NumGareF = 1000)
    On Error GoTo err_classificaSocietaConFiltroGare
    Dim qdfSelClassifica As Object
    Dim rcsSelClassifica As Object
    Dim i As Integer
    Dim NumGare As Integer

    Const sqlAccodaClassifica As String = "INSERT INTO ClassificaSocietà ( CodSocietà, IdLocalità, Punteggio, IdFascia ) " & _
                                           "SELECT ClassificaSocietaTemp.CodSocietà, ClassificaSocietaTemp.IdLocalità, Sum(ClassificaSocietaTemp.Punteggio) AS Punti, ClassificaSocietaTemp.IdFascia " & _
                                           "FROM ClassificaSocietaTemp " & _
                                           "GROUP BY ClassificaSocietaTemp.CodSocietà, ClassificaSocietaTemp.IdLocalità, ClassificaSocietaTemp.IdFascia"
    Const sqlAccodaClassificaFiltro As String = "INSERT INTO ClassificaSocietaTemp " & _
                                        "SELECT ClassificaSocietaTempFiltro.* " & _
                                        "FROM ClassificaSocietaTempFiltro"
    Const sqlAccodaClassificaFiltroMP As String = "INSERT INTO ClassificaSocietaTemp " & _
                                        "SELECT ClassificaSocietaTempFiltroMP.* " & _
                                        "FROM ClassificaSocietaTempFiltroMP"
    Const sqlAccodaClassificaFiltroGaraCat As String = "INSERT INTO ClassificaSocietaTemp " & _
                                        "SELECT ClassificaSocietaTempFiltroGaraCat.* " & _
                                        "FROM ClassificaSocietaTempFiltroGaraCat"

    'CurrentDb.Execute ("delete * from ClassificaSocietaTemp")
    CurrentDb.Execute ("delete * from ClassificaSocietaTempFiltro")
    CurrentDb.Execute ("delete * from ClassificaSocietaTempFiltroMP")
    CurrentDb.Execute ("delete * from ClassificaSocietaTempFiltroGaraCat")
    If Not Forms!LocalitàDati!LimiteGaraCat Then
        If Sesso = 0 Then
            If Not Forms!LocalitàDati!LimiteSingolaGara Then
                Set qdfSelClassifica = CurrentDb.QueryDefs("qrySelClSocieta")
            'ElseIf Forms!LocalitàDati!LimiteGaraCat Then
                'Set qdfSelClassifica = CurrentDb.QueryDefs("qrySelClSocietaGaraCat")
            Else
                Set qdfSelClassifica = CurrentDb.QueryDefs("qrySelClSocietaMP")
            End If
            qdfSelClassifica.Parameters("Forms!ImpostaLocalitàMeeting!CercaLocalità") = Forms!ImpostaLocalitàMeeting!CercaLocalità
            qdfSelClassifica.Parameters("TurnoImp") = Turno
            qdfSelClassifica.Parameters("SessoImp") = "M"
            NumGare = NumGareM 'Forms!LocalitàDati!LimiteGareClMSocieta
            For i = 1 To NumGare
                qdfSelClassifica.Execute
                CurrentDb.Execute sqlAccodaClassificaFiltro
                CurrentDb.Execute sqlAccodaClassificaFiltroMP
                'CurrentDb.Execute sqlAccodaClassificaFiltroGaraCat
                CurrentDb.Execute ("delete * from ClassificaSocietaTempFiltro")
                CurrentDb.Execute ("delete * from ClassificaSocietaTempFiltroMP")
                CurrentDb.Execute ("delete * from ClassificaSocietaTempFiltroGaraCat")
            Next i
            qdfSelClassifica.Parameters("SessoImp") = "F"
            NumGare = NumGareF 'Forms!LocalitàDati!LimiteGareClFSocieta
            For i = 1 To NumGare
                qdfSelClassifica.Execute
                CurrentDb.Execute sqlAccodaClassificaFiltro
                CurrentDb.Execute sqlAccodaClassificaFiltroMP
                'CurrentDb.Execute sqlAccodaClassificaFiltroGaraCat
                CurrentDb.Execute ("delete * from ClassificaSocietaTempFiltro")
                CurrentDb.Execute ("delete * from ClassificaSocietaTempFiltroMP")
                CurrentDb.Execute ("delete * from ClassificaSocietaTempFiltroGaraCat")
            Next i
        Else
            If Not Forms!LocalitàDati!LimiteSingolaGara Then
                Set qdfSelClassifica = CurrentDb.QueryDefs("qrySelClSocieta")
            'ElseIf Forms!LocalitàDati!LimiteGaraCat Then
                'Set qdfSelClassifica = CurrentDb.QueryDefs("qrySelClSocietaGaraCat")
            Else
                Set qdfSelClassifica = CurrentDb.QueryDefs("qrySelClSocietaMP")
            End If
            qdfSelClassifica.Parameters("Forms!ImpostaLocalitàMeeting!CercaLocalità") = Forms!ImpostaLocalitàMeeting!CercaLocalità
            qdfSelClassifica.Parameters("TurnoImp") = Turno
            qdfSelClassifica.Parameters("SessoImp") = "Z"
            NumGare = NumGareM 'Forms!LocalitàDati!LimiteGareClMSocieta
            For i = 1 To NumGare
                qdfSelClassifica.Execute
                CurrentDb.Execute sqlAccodaClassificaFiltro
                CurrentDb.Execute sqlAccodaClassificaFiltroMP
                'CurrentDb.Execute sqlAccodaClassificaFiltroGaraCat
                CurrentDb.Execute ("delete * from ClassificaSocietaTempFiltro")
                CurrentDb.Execute ("delete * from ClassificaSocietaTempFiltroMP")
                CurrentDb.Execute ("delete * from ClassificaSocietaTempFiltroGaraCat")
            Next i
        End If
    Else
        Set qdfSelClassifica = CurrentDb.QueryDefs("qrySelClSocietaGaraCat_new")
        qdfSelClassifica.Parameters("Forms!ImpostaLocalitàMeeting!CercaLocalità") = Forms!ImpostaLocalitàMeeting!CercaLocalità
        qdfSelClassifica.Parameters("TurnoImp") = Turno
        qdfSelClassifica.Parameters("limitePiazzamento") = NumGareM
        qdfSelClassifica.Execute
    End If
    'CurrentDb.Execute sqlAccodaClassifica
    'CurrentDb.Execute "Delete * from MedaglieClassificaSocieta"
    'Dim qdfAccodaMedaglie As Object
    'Set qdfAccodaMedaglie = CurrentDb.QueryDefs("CmdAccodaMedaglieClassificaSocietaConFiltro")
    'qdfAccodaMedaglie.Parameters("Forms!ImpostaLocalitàMeeting!CercaLocalità") = Forms!ImpostaLocalitàmeeting!CercaLocalità
    'qdfAccodaMedaglie.Parameters("TurnoImp") = Turno
    'qdfAccodaMedaglie.Execute
    'DoCmd.OpenQuery "cmdAggMedaglieClassificaSocieta"
    'CurrentDb.Execute "delete * from NumGarePerMedia"
    'DoCmd.OpenQuery "cmdAccodaNumGarePerMediaConFiltro"
    'DoCmd.OpenQuery "cmdAggNumgarePerMedia"

exit_classificaSocietaConFiltroGare:
    On Error Resume Next
    'CurrentDb.Execute "delete * from NumGarePerMedia"
    'CurrentDb.Execute "Delete * from MedaglieClassificaSocieta"
    'CurrentDb.Execute ("delete * from ClassificaSocietaTemp")
    CurrentDb.Execute ("delete * from ClassificaSocietaTempFiltro")
    CurrentDb.Execute ("delete * from ClassificaSocietaTempFiltroMP")
    CurrentDb.Execute ("delete * from ClassificaSocietaTempFiltroGaraCat")
    Set qdfSelClassifica = Nothing
    'Set qdfAccodaMedaglie = Nothing
    Exit Sub
err_classificaSocietaConFiltroGare:
    GestisciErrore "classificaSocietaConFiltroGare"   ' revisione: messaggio + registro + ripristino avvisi (era: MsgBox Err.Description)
    Resume exit_classificaSocietaConFiltroGare
End Sub
Function StampaBatteria()
    Dim Scheda1 As Form
    On Error Resume Next
    Set Scheda1 = Screen.ActiveForm
    If Err = 0 Then
        Scheda1.Visible = False
    End If
    DoCmd.OpenReport "MeetingStampaProgramma2", acViewPreview
End Function
Function DoppiaVincita()
    DoCmd.OpenQuery "z_qryVerificaDoppiaVincita"
End Function
Function CombinataPontedera()
    DoCmd.OpenQuery "z_qry_Pontedera_Combinata_X"
End Function
Sub aggRecordIscrizioneM(codAtleta As String, Optional Gara As String = "*")
On Error GoTo err_aggRecordIscrizione
    DoCmd.SetWarnings False
    Dim qdfAggrecIsMO As Object
    Dim qdfAggrecIsEU As Object
    Dim qdfAggrecIsIT As Object
    Set qdfAggrecIsMO = CurrentDb.QueryDefs("cmdAggRecordMOIscrizioniS")
    Set qdfAggrecIsEU = CurrentDb.QueryDefs("cmdAggRecordEUIscrizioniS")
    Set qdfAggrecIsIT = CurrentDb.QueryDefs("cmdAggRecordITIscrizioniS")
    If SysCmd(acSysCmdGetObjectState, acForm, "ImpostaLocalitàMeeting") = acObjStateOpen Then
        qdfAggrecIsMO.Parameters("LocalitaImp") = Forms!ImpostaLocalitàMeeting!CercaLocalità
        qdfAggrecIsEU.Parameters("LocalitaImp") = Forms!ImpostaLocalitàMeeting!CercaLocalità
        qdfAggrecIsIT.Parameters("LocalitaImp") = Forms!ImpostaLocalitàMeeting!CercaLocalità
    Else
        qdfAggrecIsMO.Parameters("LocalitaImp") = 0
        qdfAggrecIsEU.Parameters("LocalitaImp") = 0
        qdfAggrecIsIT.Parameters("LocalitaImp") = 0
    End If
    qdfAggrecIsMO.Parameters("CodAtletaImp") = codAtleta
    qdfAggrecIsEU.Parameters("CodAtletaImp") = codAtleta
    qdfAggrecIsIT.Parameters("CodAtletaImp") = codAtleta
    qdfAggrecIsMO.Parameters("GaraImp") = Gara
    qdfAggrecIsEU.Parameters("GaraImp") = Gara
    qdfAggrecIsIT.Parameters("GaraImp") = Gara
    qdfAggrecIsMO.Execute
    qdfAggrecIsEU.Execute
    qdfAggrecIsIT.Execute
exit_aggRecordIscrizione:
    On Error Resume Next
    Set qdfAggrecIsMO = Nothing
    Set qdfAggrecIsEU = Nothing
    Set qdfAggrecIsIT = Nothing
    Exit Sub
err_aggRecordIscrizione:
    GestisciErrore "aggRecordIscrizioneM"   ' revisione: messaggio + registro + ripristino avvisi (era: MsgBox Err.Description)
    Resume exit_aggRecordIscrizione
End Sub
Sub aggRecordIscrizioneT()
    DoCmd.SetWarnings False
    DoCmd.OpenQuery "cmdAggRecordEUIscrizioni"
    DoCmd.OpenQuery "cmdAggRecordMOIscrizioni"
    DoCmd.OpenQuery "cmdAggRecordITIscrizioni"
End Sub
Sub RisultatiAppoggio(Optional SenzaStaffette As Boolean, Optional Punteggio As Integer = 1, Optional TipoClassificaSocieta = "")
    DoCmd.SetWarnings False
    'If punteggio = 1 Then
        'CurrentDb.Execute "Delete * From RisultatiSocietaAppoggio WHERE RisultatiSocietaAppoggio.TipoAtleti=""M"""
    'Else
        'CurrentDb.Execute "Delete * From RisultatiSocietaAppoggio WHERE RisultatiSocietaAppoggio.TipoAtleti=""A"""
    'End If
    CurrentDb.Execute "Delete * From RisultatiSocietaAppoggio"
    'Call AzzeraPunteggiStaffette_Duplicate commentato rigo poichè viene eseguito in testa alla classifica società
    If Punteggio = 1 Then 'master
        If TipoClassificaSocieta = "performance" Then
            DoCmd.OpenQuery "cmdAccodaRisultatiSocietaAppoggioPerformance"
        Else
            DoCmd.OpenQuery "cmdAccodaRisultatiSocietaAppoggio"
        End If
    Else 'agonisti
        DoCmd.OpenQuery "cmdAccodaRisultatiSocietaAppoggioP2"
    End If
    If SenzaStaffette Then
        Forms!ImpostaLocalitàMeeting!SenzaStaffette = 1
        'eliminastaffette da risultati per classifica
        CurrentDb.Execute "DELETE RisultatiSocietaAppoggio.* FROM RisultatiSocietaAppoggio WHERE RisultatiSocietaAppoggio.TipoGara=2"
        'Set QdfAccodaClassifica = CurrentDb.QueryDefs("QCmdClassificaSocietàSenzaStaffette")
    Else
        'Set QdfAccodaClassifica = CurrentDb.QueryDefs("QCmdClassificaSocietà")
        Forms!ImpostaLocalitàMeeting!SenzaStaffette = 0
    End If
    Call CompilaOrdinePunteggioRisultatiSocietaAppoggio(Punteggio)
End Sub
Sub RisultatiAppoggioStagione()
    DoCmd.SetWarnings False
    CurrentDb.Execute "Delete * From RisultatiSocietaAppoggio"
    DoCmd.OpenQuery "cmdAccodaRisultatiSocietaAppoggioStagione"
    Call CompilaOrdinePunteggioRisultatiSocietaAppoggio
End Sub
Sub CompilaOrdinePunteggioRisultatiSocietaAppoggio(Optional Punteggio = 1)
On Error GoTo err_CompilaOrdinePunteggioRisultatiSocietaAppoggio
    Dim Ordine As Integer
    Dim TipoGaraTemp As Integer
    Dim CodSocietaTemp As String
    Dim rcs As Object
    Dim condizione As String
    'Dim sqlOrdinePunteggio As String

    'If punteggio = 1 Then
        'Condizione = " where TipoAtleti = ""M"" " 'tolgo righe classifica società master
    'Else
        'Condizione = " where TipoAtleti = ""A"" " 'tolgo righe classifica società agonisti
    'End If

    'sqlOrdinePunteggio = "SELECT RisultatiSocietaAppoggio.OrdinePunteggio, RisultatiSocietaAppoggio.CodSocietà " & _
        '"FROM RisultatiSocietaAppoggio " & _
        'Condizione & _
        '"ORDER BY RisultatiSocietaAppoggio.CodSocietà, RisultatiSocietaAppoggio.PuntiTab DESC"

    Const sqlOrdinePunteggio As String = "SELECT RisultatiSocietaAppoggio.OrdinePunteggio, RisultatiSocietaAppoggio.CodSocietà " & _
        "FROM RisultatiSocietaAppoggio " & _
        "ORDER BY RisultatiSocietaAppoggio.CodSocietà, RisultatiSocietaAppoggio.PuntiTab DESC"

    Set rcs = CurrentDb.OpenRecordset(sqlOrdinePunteggio)
    Do Until rcs.EOF
        Ordine = 1
        CodSocietaTemp = rcs!CodSocietà
        Do While CodSocietaTemp = rcs!CodSocietà
            rcs.Edit
            rcs!OrdinePunteggio = Ordine
            rcs.Update
            Ordine = Ordine + 1
            rcs.MoveNext
            If rcs.EOF Then
                Exit Do
            End If
        Loop
    Loop
exit_CompilaOrdinePunteggioRisultatiSocietaAppoggio:
    rcs.Close
    Set rcs = Nothing
    Exit Sub
err_CompilaOrdinePunteggioRisultatiSocietaAppoggio:
    GestisciErrore "CompilaOrdinePunteggioRisultatiSocietaAppoggio"   ' revisione: messaggio + registro + ripristino avvisi (era: MsgBox Err.Description)
    Resume exit_CompilaOrdinePunteggioRisultatiSocietaAppoggio
End Sub
Function ClassificaSocietaPerformance(Turno, Optional SenzaStaffette As Boolean)
On Error GoTo err_ClassificaSocietaPerformance
    Dim Messaggio As String
    Dim rcsSottolimite As Object
    Dim NumAggiunte As Integer
    Dim i As Integer
    Dim sqlAccodaSottolimite As String
    Dim sqlSottolimiteParam1 As String
    Dim rcsLimitePunti As Object
    Dim qdefAggPuntiLimite As Object
    Dim LimitePuntiRif As Single 'punteggio tabellare minimo assoluto delle prestazioni della giornata

    TipoStampa = 4 'personalizza il titolo del report classifica società

    DoCmd.SetWarnings False
    If DCount("CodiceAtleta", "QryRisultati", "EsitoGara=1") = 0 Then
        Beep
        Messaggio = "Nessun Risultato gara ancora inserito"
        MsgBox Messaggio
        Exit Function
    End If
    Set rcsLimitePunti = CurrentDb.OpenRecordset("qryPrestazioneLimiteRif")
    LimitePuntiRif = rcsLimitePunti!PuntiTab
    Set rcsLimitePunti = Nothing
    'elimino risultati olre il limite
    CurrentDb.Execute "DELETE * FROM RisultatiSocietaAppoggio WHERE RisultatiSocietaAppoggio.OrdinePunteggio > " & Forms!LocalitàDati!LimitePerformance
    'accodo tabella gare sottolimite---------------------------------
    CurrentDb.Execute "Delete * from RisultatiPerfomanceSottolimite"
    DoCmd.OpenQuery "cmdAccodaRisultatiPerformaceSottolimite"

    Set qdefAggPuntiLimite = CurrentDb.QueryDefs("cmdAggPunteggioLimitePerformance")
    qdefAggPuntiLimite.Parameters("PunteggioImp") = LimitePuntiRif
    qdefAggPuntiLimite.Execute
    Set rcsSottolimite = CurrentDb.OpenRecordset("RisultatiPerfomanceSottolimite")
    Do Until rcsSottolimite.EOF
        NumAggiunte = Forms!LocalitàDati!LimitePerformance - rcsSottolimite!OrdinePunteggio
        sqlSottolimiteParam1 = rcsSottolimite!CodSocietà
        sqlAccodaSottolimite = "INSERT INTO RisultatiSocietaAppoggio " & _
            "SELECT RisultatiPerfomanceSottolimite.* " & _
            "FROM RisultatiPerfomanceSottolimite " & _
            "WHERE RisultatiPerfomanceSottolimite.CodSocietà=""" & sqlSottolimiteParam1 & """"
        For i = 1 To NumAggiunte
            CurrentDb.Execute sqlAccodaSottolimite
        Next i
        rcsSottolimite.MoveNext
    Loop
    CurrentDb.Execute "UPDATE RisultatiSocietaAppoggio SET RisultatiSocietaAppoggio.Punteggio = [PuntiTab]"
exit_ClassificaSocietaPerformance:
    On Error Resume Next
    CurrentDb.Execute "Delete * from RisultatiPerrfomanceSottolimite"
    Set rcsSottolimite = Nothing
    Set rcsLimitePunti = Nothing
    Set qdefAggPuntiLimite = Nothing
    Exit Function
err_ClassificaSocietaPerformance:
    GestisciErrore "ClassificaSocietaPerformance"   ' revisione: messaggio + registro + ripristino avvisi (era: MsgBox Err.Description)
    Resume exit_ClassificaSocietaPerformance
End Function
Function ClassificaSocietaPerformanceStagione()
On Error GoTo err_ClassificaSocietaPerformanceStagione
    Dim Messaggio As String
    Dim rcsSottolimite As Object
    Dim NumAggiunte As Integer
    Dim i As Integer
    Dim sqlAccodaSottolimite As String
    Dim sqlSottolimiteParam1 As String
    Dim rcsLimitePunti As Object
    Dim qdefAggPuntiLimite As Object
    Dim LimitePuntiRif As Single 'punteggio tabellare minimo assoluto delle prestazioni della giornata
    Dim QdfAccodaClassifica As Object
    Dim qdfAccodaNumGare As Object
    Dim limite As Integer

    limite = 20
    TipoStampa = 5 'personalizza il titolo del report classifica società
    CurrentDb.Execute "DELETE * FROM ClassificaStagionale"
    Call RisultatiAppoggioStagione   'Assegno ordine progressivo ai risultati individuali per società su tutto l'archivio corrente

    Set rcsLimitePunti = CurrentDb.OpenRecordset("qryPrestazioneLimiteRif")
    LimitePuntiRif = rcsLimitePunti!PuntiTab
    Set rcsLimitePunti = Nothing
    'elimino risultati olre il limite
    CurrentDb.Execute "DELETE * FROM RisultatiSocietaAppoggio WHERE RisultatiSocietaAppoggio.OrdinePunteggio > 20" '& Forms!LocalitàDati!LimitePerformance
    'accodo tabella gare sottolimite---------------------------------
    CurrentDb.Execute "Delete * from RisultatiPerfomanceSottolimite"
    DoCmd.OpenQuery "cmdAccodaRisultatiPerformaceSottolimiteStagione"

    Set qdefAggPuntiLimite = CurrentDb.QueryDefs("cmdAggPunteggioLimitePerformance")
    qdefAggPuntiLimite.Parameters("PunteggioImp") = LimitePuntiRif
    qdefAggPuntiLimite.Execute
    Set rcsSottolimite = CurrentDb.OpenRecordset("RisultatiPerfomanceSottolimite")
    Do Until rcsSottolimite.EOF
        NumAggiunte = limite - rcsSottolimite!OrdinePunteggio
        sqlSottolimiteParam1 = rcsSottolimite!CodSocietà
        sqlAccodaSottolimite = "INSERT INTO RisultatiSocietaAppoggio " & _
            "SELECT RisultatiPerfomanceSottolimite.* " & _
            "FROM RisultatiPerfomanceSottolimite " & _
            "WHERE RisultatiPerfomanceSottolimite.CodSocietà=""" & sqlSottolimiteParam1 & """"
        For i = 1 To NumAggiunte
            CurrentDb.Execute sqlAccodaSottolimite
        Next i
        rcsSottolimite.MoveNext
    Loop
    Set QdfAccodaClassifica = CurrentDb.QueryDefs("QCmdClassificaSocietàStagione")
    QdfAccodaClassifica.Execute
    CurrentDb.Execute "UPDATE ClassificaStagionale SET ClassificaStagionale.IdFascia = 0"
    CurrentDb.Execute "delete * from NumGarePerMedia"
    Set qdfAccodaNumGare = CurrentDb.QueryDefs("cmdAccodaNumGarePerMediaStagione")
    qdfAccodaNumGare.Execute
    DoCmd.OpenQuery "cmdAggNumgarePerMediaStagione"
    Call OrdinamentoClassificaSocietaStagione
    Dim DocName As String
    DocName = "ClassificaStagionale"
    DoCmd.OpenReport DocName, A_PREVIEW, , , , "Performance"
    'Call ReportClassificaSocieta
exit_ClassificaSocietaPerformanceStagione:
    On Error Resume Next
    CurrentDb.Execute "Delete * from RisultatiPerfomanceSottolimite"
    Set rcsSottolimite = Nothing
    Set rcsLimitePunti = Nothing
    Set qdefAggPuntiLimite = Nothing
    CurrentDb.Execute "delete * from NumGarePerMedia"
    CurrentDb.Execute "delete * from RisultatiSocietaAppoggio"
    Set QdfAccodaClassifica = Nothing
    Set qdfAccodaNumGare = Nothing
    Exit Function
err_ClassificaSocietaPerformanceStagione:
    GestisciErrore "ClassificaSocietaPerformanceStagione"   ' revisione: messaggio + registro + ripristino avvisi (era: MsgBox Err.Description)
    Resume exit_ClassificaSocietaPerformanceStagione
End Function
Sub ReportClassificaSocieta(Optional TipoClassificaSocieta As String = "", Optional Punteggio As Integer = 1)
    Dim DocName As String
    Dim NomeFileLoc As String
    Dim nomeFileClassificaSocietaWeb As String
    Dim percorsoWeb As String

    NomeFileLoc = NomefileLocalita
    percorsoWeb = PercorsoDatabase & "appoggiofile\web\" & NomeFileLoc & "\"
    If Dir(percorsoWeb, vbDirectory) = "" Then
        MkDir (percorsoWeb)
    End If
    DocName = "ClassificaSocietà"
    If Punteggio = 2 Then
        TipoClassificaSocieta = "Agonisti"
    End If
    DoCmd.OpenReport DocName, A_PREVIEW, , , , TipoClassificaSocieta
    If Punteggio = 1 Then 'master
        If TipoClassificaSocieta = "performance" Then
            nomeFileClassificaSocietaWeb = "03_" & NomeFileLoc & "_classificasocieta.txt"
        Else
            nomeFileClassificaSocietaWeb = "01_" & NomeFileLoc & "_classificasocieta.txt"
        End If
    Else 'agonisti
        nomeFileClassificaSocietaWeb = "02_" & NomeFileLoc & "_classificasocieta.txt"
    End If
    Call ClassificaSocietaWeb(nomeFileClassificaSocietaWeb, NomeFileLoc, percorsoWeb, TipoClassificaSocieta)
End Sub
Sub PiazzamentoSoloRegione(GaraNum As Long, Id As Long)
    Dim db As Object
    Dim RisultatiQ As Object
    Dim Risultati As Object
    Dim QdfPunteggi As Object
    Dim Temp As Single
    Dim i As Integer
    Dim x As Integer
    Dim Sesso As String
    Dim CategoriaTemp As String
    Dim SessoTemp As String

    Set db = CurrentDb()

    Set RisultatiQ = db.QueryDefs("QryRisultatiSoloRegione")
    RisultatiQ.Parameters("GaraImp") = Id
    Set Risultati = RisultatiQ.OpenRecordset()
    Do Until Risultati.EOF
        SessoTemp = Risultati!Sesso
        Do While Risultati!Sesso = SessoTemp
            CategoriaTemp = Risultati!Categoria
            i = 1
            Temp = 0
            Do While Risultati!Categoria = CategoriaTemp
                If Risultati!TempoGara > Temp Then
                    x = i
                    Risultati.Edit
                    Risultati!Piazzamento = x
                    Risultati.Update
                    Temp = Risultati!TempoGara
                Else
                    Risultati.Edit
                    Risultati!Piazzamento = x
                    Risultati.Update
                End If
                i = i + 1
                Risultati.MoveNext
                If Risultati.EOF Then
                    Exit Do
                End If
            Loop
            If Risultati.EOF Then
                Exit Do
            End If
        Loop
        If Risultati.EOF Then
            Exit Do
        End If
    Loop
    RisultatiQ.Close
    Risultati.Close
End Sub
Sub aggiornaPrimatoCat()
    DoCmd.SetWarnings False
    DoCmd.OpenQuery ("cmdAggPrimatoCat")
End Sub
Sub prova()
    Const sqlAggCampoGaraErrato1 As String = "UPDATE ImportIscrizioniRigaCampi SET ImportIscrizioniRigaCampi.NomeCampo = Replace([nomeCampo],""dr"",""DO"") WHERE ImportIscrizioniRigaCampi.Ordine >90"
    Const sqlAggCampoGaraErrato2 As String = "UPDATE ImportIscrizioniRigaCampi SET ImportIscrizioniRigaCampi.NomeCampo = Replace([nomeCampo],""ds"",""DO"") WHERE ImportIscrizioniRigaCampi.Ordine >90"
    Const sqlAggCampoGaraErrato3 As String = "UPDATE ImportIscrizioniRigaCampi SET ImportIscrizioniRigaCampi.NomeCampo = Replace([nomeCampo],""df"",""FA"") WHERE ImportIscrizioniRigaCampi.Ordine >90"
    Const sqlAggCampoGaraErrato4 As String = "UPDATE ImportIscrizioniRigaCampi SET ImportIscrizioniRigaCampi.NomeCampo = Replace([nomeCampo],""rn"",""RA"") WHERE ImportIscrizioniRigaCampi.Ordine >90"

    CurrentDb.Execute (sqlAggCampoGaraErrato1)
    CurrentDb.Execute (sqlAggCampoGaraErrato2)
    CurrentDb.Execute (sqlAggCampoGaraErrato3)
    CurrentDb.Execute (sqlAggCampoGaraErrato4)
End Sub
Function ResetTabTemp()
    Dim RcsTab As Object
    Set RcsTab = CreateObject("ADODB.Recordset")   ' late binding (era: As New ADODB.Recordset)

    RcsTab.Open "TabelleTemp", CurrentProject.Connection

    On Error Resume Next
    Do Until RcsTab.EOF
        'If RcsTab!Elimina Then
            'CurrentDb.TableDefs.Delete RcsTab!NomeTabella
        'Else
            CurrentDb.Execute "delete * from " & RcsTab!nomeTabella
        'End If
        RcsTab.MoveNext
    Loop
    On Error GoTo 0
    RcsTab.Close
    Set RcsTab = Nothing
End Function
Sub OrdinamentoProgrammaStaffette()
    Dim sqlTxt As String
    Dim qdfStaffette As Object
    Dim rcsStaffette As Object
    Dim IdGaraLocalitaTemp As Long
    Dim i As Integer
    Dim Ordinamento As String

    Ordinamento = " ORDER BY GareLocalità.Turno, GareLocalità.GaraNum, Staffette.Sesso, IIf([DescCategorie]![TipoAtleta]=""A"",[Desccategorie]![Ordinamento]*-1,[DescCategorie]![Ordinamento]) DESC , IIf([min]=0 And [sec]=0,0,1), [Min]*60+[Sec]+[Cent]/100 DESC , Società.Società"
    'If Not Forms!ProgrammaGareMeeting!StaffetteSenzaDettagli Then
        'Ordinamento = " ORDER BY GareLocalità.Turno, GareLocalità.GaraNum, Staffette.Sesso, IIf([min]=0 And [sec]=0,0,1), [Min]*60+[Sec]+[Cent]/100 DESC, DescCategorie.Ordinamento DESC, Società.Società"
    'Else
        'Ordinamento = " ORDER BY GareLocalità.Turno, GareLocalità.GaraNum, Staffette.Sesso, DescCategorie.Ordinamento DESC, IIf([min]=0 And [sec]=0,0,1), [Min]*60+[Sec]+[Cent]/100 DESC, Società.Società"
    'End If
    sqlTxt = "SELECT Staffette.OrdineTempoIscrizione, Staffette.IdGaraLocalità " & _
             "FROM Società INNER JOIN (DescCategorie INNER JOIN (GareLocalità INNER JOIN Staffette ON GareLocalità.IdGaraLocalità = Staffette.IdGaraLocalità) ON DescCategorie.Categoria = Staffette.CategoriaStaffetta) ON Società.CodSocietà = Staffette.CodSocietà " & _
             "WHERE GareLocalità.IdLocalità = " & Forms!ImpostaLocalitàMeeting!CercaLocalità & " " & Ordinamento

    Set qdfStaffette = CurrentDb.CreateQueryDef("", sqlTxt)
    Set rcsStaffette = qdfStaffette.OpenRecordset()
    Do Until rcsStaffette.EOF
        IdGaraLocalitaTemp = rcsStaffette!IdGaraLocalità
        i = 1
        Do While IdGaraLocalitaTemp = rcsStaffette!IdGaraLocalità
            rcsStaffette.Edit
            rcsStaffette!OrdineTempoIscrizione = i
            rcsStaffette.Update
            i = i + 1
            rcsStaffette.MoveNext
            If rcsStaffette.EOF Then
                Exit Do
            End If
        Loop
        If rcsStaffette.EOF Then
            Exit Do
        End If
    Loop
End Sub
Sub ProgressivoRicevute()
    Dim sqlTxt As String
    Dim qdfRicevute As Object
    Dim rcsRicevute As Object
    Dim i As Integer
    Dim societaTemp As String
    Dim rcsRicevuteLibere As Object
    Dim NumeriLiberi(1 To 500) As Long

    DoCmd.SetWarnings False
    CurrentDb.Execute "delete * from NumRicevuteDisponibili"
    DoCmd.OpenQuery "cmdAggNumRicevutaTemp"
    DoCmd.OpenQuery "cmdAggNumeriConOffsetRicevute"
    DoCmd.OpenQuery "cmdAccodaNumRicevutaDisponibile"
    Set rcsRicevuteLibere = CurrentDb.OpenRecordset("QryNumRicevuteDisponibili")
    i = 1
    Do Until rcsRicevuteLibere.EOF
        NumeriLiberi(i) = rcsRicevuteLibere!NumOffset
        rcsRicevuteLibere.MoveNext
        i = i + 1
    Loop
    rcsRicevuteLibere.Close
    CurrentDb.Execute "Delete * from NumRicevutaTemp"
    CurrentDb.Execute "delete * from NumRicevuteDisponibili"

    'sqltxt = "SELECT Ricevute.Progressivo, ricevute.società FROM (Ricevute INNER JOIN Società ON Ricevute.CodSocietà = " & _
             '"Società.CodSocietà) INNER JOIN Regioni ON Società.CodRegSocietà = Regioni.Codice " & _
             '"WHERE Ricevute.IdLocalità = " & Forms!ImpostaLocalitàMeeting!CercaLocalità & _
             '" ORDER BY Regioni.Straniera, Regioni.DescNazione, Regioni.Regione, Società.Società"
    sqlTxt = "SELECT Ricevute.Progressivo, ricevute.società FROM (Ricevute INNER JOIN Società ON Ricevute.CodSocietà = " & _
             "Società.CodSocietà) INNER JOIN Regioni ON Società.CodRegSocietà = Regioni.Codice " & _
             "WHERE Ricevute.Progressivo = 0  AND Ricevute.IdLocalità = " & Forms!ImpostaLocalitàMeeting!CercaLocalità & _
             " ORDER BY Regioni.Straniera, Regioni.DescNazione, Regioni.Regione, Società.Società"
    Set qdfRicevute = CurrentDb.CreateQueryDef("", sqlTxt)
    Set rcsRicevute = qdfRicevute.OpenRecordset()
    i = 0
    Do Until rcsRicevute.EOF
        i = i + 1
        societaTemp = rcsRicevute!Società
        Do While societaTemp = rcsRicevute!Società
            rcsRicevute.Edit
            rcsRicevute!Progressivo = NumeriLiberi(i) 'I + Forms!LocalitàDati!OffsetRicevute
            rcsRicevute.Update
            rcsRicevute.MoveNext
            If rcsRicevute.EOF Then
                Exit Do
            End If
        Loop
        If rcsRicevute.EOF Then
            Exit Do
        End If
    Loop
End Sub
Function EsportaTempiRecord()
    Dim risposta As Integer
    Dim NomeFile As String
    Dim NomeFileModello As String
    Dim Percorso As String
    Dim StringaComando As String

    risposta = AccodaTempiRecordAggiornati(1)
    Percorso = PercorsoDatabase & "AppoggioFile\"
    NomeFile = Percorso & "TempiRecord.xls"
    On Error GoTo err_EsportaProgrammaInExcel_fileAperto
    If Dir(NomeFile) <> "" Then
        Kill NomeFile
    End If
    NomeFileModello = PercorsoDatabase & "\Modelli\TempiRecord_Ori.xls"
    FileCopy NomeFileModello, NomeFile
    DoCmd.TransferSpreadsheet acExport, acSpreadsheetTypeExcel9, "qryTempiRecordEsp", NomeFile
    MsgBox "Attenzione!!!. La Tabella dei Tempi Record in formato xls è stata salvata all'interno della seguente percorso " & PercorsoDatabase & "AppoggioFile\...", vbInformation + vbOKOnly, "Percorso di salvataggio"
    MyShell Chr$(34) & NomeFile & Chr$(34), 1, 0
exit_EsportaTempiRecord:
    On Error Resume Next
    'CurrentDb.Execute "delete * from TempiRecordEsp"
    'CurrentDb.Execute "delete * from TempiRecordTemp"
    'CurrentDb.Execute "delete * from IdRecordManifestazioneVerifica"
    Exit Function
err_EsportaProgrammaInExcel_fileAperto:
    MsgBox "ATTENZIONE!!!" & vbCrLf & vbCrLf & "Probabilmente il file di excel risulta già aperto" _
    & vbCrLf & "CHIUDERE IL FILE PRIMA DELLA NUOVA ESPORTAZIONE", vbInformation + vbOKOnly, "File Aperto"
End Function
Function AccodaTempiRecordAggiornati(Optional Tipo As Integer = 2)
    Dim risposta As Integer

    DoCmd.SetWarnings False
    CurrentDb.Execute "delete * from TempiRecordEsp"
    CurrentDb.Execute "delete * from TempiRecordTemp"

    'risposta = AggIdRecordMancanti()
    CurrentDb.Execute "delete * from IdRecordManifestazioneVerifica"
    DoCmd.OpenQuery "cmdAccodaIdRecordPerVerificaTot"
    DoCmd.OpenQuery "cmdTempiRecordResetPrimatoInGareTot"
    DoCmd.OpenQuery "cmdTempiRecordAccodaPrimatoInGareTemp"
    DoCmd.OpenQuery "cmdTempiRecordAggPrimatoInGareTot"

    DoCmd.OpenQuery "cmdTempiRecordAggIdRecordInStaffette"
    DoCmd.OpenQuery "cmdTempiRecordResetPrimatoInStaffette"
    DoCmd.OpenQuery "cmdTempiRecordAggPrimatoInStaffette"
    If Tipo = 1 Then
        DoCmd.OpenQuery "cmdTempiRecordAggPrimatoInStaffetteNuovi"
        DoCmd.OpenQuery "cmdTempiRecordAggPrimatoInGareNuovi"
    End If

    DoCmd.OpenQuery "cmdTempiRecordAccodaEsp"
    DoCmd.OpenQuery "cmdTempiRecordAccodaEspStaffette"
    DoCmd.OpenQuery "cmdTempiRecordAccodaEspNonMigliorati"
    DoCmd.OpenQuery "cmdTempiRecordAccodaEspEguagliati"
End Function
Sub AggFasceUisp()
    CurrentDb.Execute "delete * from fasce"
    DoCmd.OpenQuery "cmdAccodaFasceUisp"
    DoCmd.OpenQuery "cmdAtletiSocietàCoppaToscana"
    Dim Fasce As Object
    Set Fasce = CreateObject("ADODB.Recordset")   ' late binding (era: As New ADODB.Recordset)
    Fasce.Open "SELECT Fasce.IdFascia, Fasce.NumeroAtleti FROM Fasce ORDER BY Fasce.NumeroAtleti DESC", CurrentProject.Connection
    Do Until Fasce.EOF
        CurrentProject.Connection.cmdAggFasciaSocietà Fasce!IdFascia, Fasce!NumeroAtleti
        Fasce.MoveNext
    Loop
    Fasce.Close
    Set Fasce = Nothing
End Sub
Sub AggFasceFIN()
    CurrentDb.Execute "delete * from fasce"
    DoCmd.OpenQuery "cmdAccodaFasceFin"
    'DoCmd.OpenQuery "cmdAtletiSocietaRegionaliFin"
    Dim Fasce As Object
    Set Fasce = CreateObject("ADODB.Recordset")   ' late binding (era: As New ADODB.Recordset)
    Fasce.Open "SELECT Fasce.IdFascia, Fasce.NumeroAtleti FROM Fasce ORDER BY Fasce.NumeroAtleti DESC", CurrentProject.Connection
    Do Until Fasce.EOF
        CurrentProject.Connection.cmdAggFasciaSocietà Fasce!IdFascia, Fasce!NumeroAtleti
        Fasce.MoveNext
    Loop
    Fasce.Close
    Set Fasce = Nothing
End Sub
Function AggFasceFINTabellaRif()
    DoCmd.SetWarnings False
    DoCmd.OpenQuery "cmdAtletiSocietaRegionaliFin"
End Function
Function ControlloDuplicati(filtro As String, tabella As String)
    ControlloDuplicati = DCount("*", tabella, filtro)
End Function
Function RiepilogoAtletiStaffette()
On Error GoTo err_RiepilogoAtletiStaffette
    Dim risposta As Integer
    Dim NomeFile As String
    Dim NomeFileModello As String
    Dim Percorso As String
    Dim NomeTab As String

    Percorso = PercorsoDatabase & "AppoggioFile\"
    NomeFile = Replace(Forms!LocalitàDati!Località, ".", "")
    NomeFile = Replace(NomeFile, "'", "")
    NomeFile = Replace(NomeFile, " ", "")
    NomeFile = Replace(NomeFile, """", "")
    NomeFile = Replace(NomeFile, "/", "-")
    NomeFile = Replace(NomeFile, "\", "-")
    NomeFile = Percorso & Format(NomeFile, ">") & "_RiepilogoAtletiStaffette.xls"
    On Error GoTo err_RiepilogoAtletiStaffette
    If Dir(NomeFile) <> "" Then
        Kill NomeFile
    End If
    NomeFileModello = PercorsoDatabase & "modelli\" & "RiepilogoAtletiStaffette.xls"
    FileCopy NomeFileModello, NomeFile
    NomeTab = "qryConteggioAtletiStaffetteMasterAgonisti"
    DoCmd.TransferSpreadsheet acExport, acSpreadsheetTypeExcel9, NomeTab, NomeFile
    MsgBox "Attenzione!!!. La previsione dei tempi gara è stata salvata all'interno della seguente percorso" & PercorsoDatabase & "AppoggioFile\...", vbInformation + vbOKOnly, "Percorso di salvataggio"
    MyShell Chr$(34) & NomeFile & Chr$(34), 1, 0
exit_RiepilogoAtletiStaffette:
    On Error Resume Next
    Exit Function
err_RiepilogoAtletiStaffette:
    MsgBox "ATTENZIONE!!!" & vbCrLf & vbCrLf & "Probabilmente il file di excel risulta già aperto" _
    & vbCrLf & "CHIUDERE IL FILE PRIMA DELLA NUOVA ESPORTAZIONE", vbInformation + vbOKOnly, "File Aperto"
    Resume exit_RiepilogoAtletiStaffette
End Function
Function ResetRecordManifestazione()
    Dim risposta As Integer
    risposta = MsgBox("ATTENZIONE!!!" & vbCrLf & "Confermi la cancellazione dei record manifestazione? " & _
        vbCrLf & vbCrLf & "dopo la cancellazione per la corretta gestione è necessario ripetere l'importazione", vbExclamation + vbOKCancel, _
        "CANCELLAZIONE RECORD")
    If risposta = vbOK Then
        On Error Resume Next
        DoCmd.DeleteObject acTable, "ImportaRecordXls"
        On Error GoTo 0
        CurrentDb.Execute "Delete * from TempiRecordImp"
        DoCmd.OpenQuery "cmdTempiRecordResetIdRecordInGare"
        DoCmd.OpenQuery "cmdTempiRecordResetIdRecordInStaffette"
        CurrentDb.Execute "Delete * from TempiRecordAtleti WHERE TempiRecordAtleti.IdLocalità = " & Forms!ImpostaLocalitàMeeting!CercaLocalità
        CurrentDb.Execute "DELETE * FROM TempiRecord WHERE TempiRecord.IdLocalità = " & Forms!ImpostaLocalitàMeeting!CercaLocalità
    End If
End Function
Sub AzzeraPunteggiStaffette_Duplicate_old(Optional numStaffette As Integer = 1)
    DoCmd.SetWarnings False
    'DoCmd.OpenQuery ("cmdCreaStaffette_Duplicate")
    CurrentDb.Execute ("delete * from Staffette_Duplicate_AzzeraPunteggi")
    DoCmd.OpenQuery ("cmdAccodaStaffettePrincipali")
    DoCmd.OpenQuery ("cmdStaffetteDuplicateAzzeraPunteggi_old")
    CurrentDb.Execute ("delete * from Staffette_Duplicate_AzzeraPunteggi")
End Sub
Sub AzzeraPunteggiStaffette_Duplicate(Optional numStaffette As Integer = 1)
    Dim i As Integer

    DoCmd.SetWarnings False
    CurrentDb.Execute ("delete * from Staffette_ClassificaSocieta_Appoggio") 'azzero tabella per appoggio per staffette uguali (chiave univoca per sesso/categoria/gara)
    CurrentDb.Execute ("delete * from Staffette_ClassificaSocieta_Appoggio_SoloGara") 'azzero tabella per appoggio per staffette uguali (chiave univoca per sesso/categoria/gara)
    CurrentDb.Execute ("delete * from Staffette_Duplicate_AzzeraPunteggi") 'azzero elenco steffette con punteggio valido
    For i = 1 To numStaffette
        If Forms!LocalitàDati!TipoNumStaffetteDuplicateValide = 1 Then
            DoCmd.OpenQuery ("cmdAccodaStaffettePrincipaliClSocietaFiltro") 'inserisco staffette univoche gara e categoria in tabella di appoggio
            DoCmd.OpenQuery ("cmdAccodaStaffettePrincipaliClSocieta") 'inserisco le staffette univoche in elenco definitivo
        Else
            DoCmd.OpenQuery ("cmdAccodaStaffettePrincipaliClSocietaFiltroSoloGara") 'inserisco staffette univoche solo gara in tabella di appoggio
            DoCmd.OpenQuery ("cmdAccodaStaffettePrincipaliClSocietaSoloGara") 'inserisco le staffette univoche in elenco definitivo
        End If
        'DoCmd.OpenQuery ("cmdAccodaStaffettePrincipaliClSocieta") 'inserisco le staffette univoche in elenco definitivo
        CurrentDb.Execute ("delete * from Staffette_ClassificaSocieta_Appoggio") 'cancello elenco di appoggio per ripetizione ciclo
        CurrentDb.Execute ("delete * from Staffette_ClassificaSocieta_Appoggio_SoloGara") 'cancello elenco di appoggio per ripetizione ciclo
    Next i
    DoCmd.OpenQuery ("cmdStaffetteDuplicateAzzeraPunteggi")
    CurrentDb.Execute ("delete * from Staffette_ClassificaSocieta_Appoggio")
    CurrentDb.Execute ("delete * from Staffette_ClassificaSocieta_Appoggio_SoloGara") 'azzero tabella per appoggio per staffette uguali (chiave univoca per sesso/categoria/gara)
    CurrentDb.Execute ("delete * from Staffette_Duplicate_AzzeraPunteggi")
End Sub

Function ClassificaStagionaleSocietà_Agonisti()
    Dim db As Object
    Dim qdfClassifica As Object
    Dim rcsClassifica As Object
    Dim i As Integer
    Dim Temp As Long
    Dim risposta As Integer

    DoCmd.SetWarnings False
    Forms!inizio!Parametro1 = UltimaDataStagione
    CurrentDb.Execute "DELETE * FROM ClassificaStagionale"
    CurrentDb.Execute "DELETE * FROM NumProveStagionale"
    CurrentDb.Execute "DELETE * FROM SocietaPerLocalita"
    DoCmd.OpenQuery "cmdAtletiSocietàCoppaToscanaAgonisti"
    Set db = CurrentDb()
    Set qdfClassifica = db.QueryDefs("QCmdClassificaStagionaleAgonisti")
    qdfClassifica.Parameters("CampionatoImp") = 2 'Forms!ClassificaStagionale!TipoCampionato
    qdfClassifica.Parameters("[Forms]![ClassificaStagionale]![MaggiorazioneBonus]") = Forms!ClassificaStagionale!MaggiorazioneBonus
    qdfClassifica.Parameters("[Forms]![ClassificaStagionale]![ProveBonus]") = Forms!ClassificaStagionale!ProveBonus
    qdfClassifica.Execute
    DoCmd.OpenQuery "cmdAccodaSocietaPerLocalitaAgonisti" 'conteggio manifestazioni della societa per assegnazione bonus 10% in tabella SocietaPeLocalita
    DoCmd.OpenQuery "cmdAccodaNumProveStagionale" 'accoda numero prove classifica stagionale in tabella NumProveStagionale per successivo aggiornamento tabella classificaStagionale
    DoCmd.OpenQuery "cmdAggNumProveStagionale" 'aggiorno numero prove stagionali in tabella ClassificaStagionale
    DoCmd.OpenQuery "cmdAggClassificaStagionale" 'aggiorno bonus e punteggio totale
    Set rcsClassifica = db.OpenRecordset("ClassificaStagionale")
    If Not rcsClassifica.EOF Then
        i = 0
        Do Until rcsClassifica.EOF
            i = i + 1
            rcsClassifica.Edit
            rcsClassifica!Piazzamento = i
            rcsClassifica.Update
            rcsClassifica.MoveNext
            If rcsClassifica.EOF Then
                Exit Do
            End If
        Loop
        rcsClassifica.Close
        qdfClassifica.Close
        CurrentDb.Execute "DELETE * FROM NumProveStagionale"
        CurrentDb.Execute "DELETE * FROM SocietaPerLocalita"
        Dim DocName As String
        DocName = "ClassificaStagionale"
        DoCmd.OpenReport DocName, A_PREVIEW, , , , "agonisti"
    Else
        Beep
        risposta = MsgBox("Attenzione classifica stagionale non stampabile.@Premere 'OK' per proseguire.", vbOKOnly, "Classifca non stampabile")
    End If
    DoCmd.SetWarnings True
End Function
Function AggFuoriGaraReset()
    DoCmd.SetWarnings False
    DoCmd.OpenQuery ("cmdAggFuoriGaraReset")
End Function
Sub RegistrazioniAutomatiche()
    Dim SqlTxt1 As String
    Dim SqlTxt2 As String
    Dim RcsNuoveIscrizioni As Object
    Set RcsNuoveIscrizioni = CreateObject("ADODB.Recordset")   ' late binding (era: As New ADODB.Recordset)
    Dim rcsLocalità As Object
    Set rcsLocalità = CreateObject("ADODB.Recordset")   ' late binding (era: As New ADODB.Recordset)

    SqlTxt1 = "SELECT MeetingIscrizioni.Registrazione"
    SqlTxt1 = SqlTxt1 & " FROM MeetingIscrizioni"
    SqlTxt1 = SqlTxt1 & " WHERE MeetingIscrizioni.IdLocalità= " & Forms!ImpostaLocalitàMeeting!CercaLocalità & " AND MeetingIscrizioni.Registrazione = 0;"
    SqlTxt2 = "SELECT Località.ProgressivoGare"
    SqlTxt2 = SqlTxt2 & " FROM Località"
    SqlTxt2 = SqlTxt2 & " WHERE Località.IdLocalità = " & Forms!ImpostaLocalitàMeeting!CercaLocalità & ";"
    rcsLocalità.Open SqlTxt2, CurrentProject.Connection, adOpenKeyset, adLockOptimistic
    RcsNuoveIscrizioni.Open SqlTxt1, CurrentProject.Connection, adOpenKeyset, adLockOptimistic
    Do Until RcsNuoveIscrizioni.EOF
        rcsLocalità!ProgressivoGare = rcsLocalità!ProgressivoGare + 1
        rcsLocalità.Update
        RcsNuoveIscrizioni!Registrazione = rcsLocalità!ProgressivoGare
        RcsNuoveIscrizioni.Update
        RcsNuoveIscrizioni.MoveNext
    Loop
    Set RcsNuoveIscrizioni = Nothing
    Set rcsLocalità = Nothing
End Sub
Function IscrizioniFinali()
    Dim risposta As Integer
    DoCmd.SetWarnings False
    risposta = CancIscrizioniFinali()
    DoCmd.OpenQuery ("cmdAccodaIscrizioniFinali")
    Call RegistrazioniAutomatiche
End Function
Function CancIscrizioniFinali()
    DoCmd.SetWarnings False
    DoCmd.OpenQuery ("cmdResetIdGaraDest")
    DoCmd.OpenQuery ("cmdAggIdGaraDestFinali")
    DoCmd.OpenQuery ("cmdCancIscrizioniFinale")
End Function
Sub AggFlagPuntiValidiClSocietà()
    DoCmd.SetWarnings False
    Dim i As Integer
    Dim NumGare As Integer

    NumGare = Forms!LocalitàDati!MaxGareAtleta
    CurrentDb.Execute "delete * from Y_TempGaraLocalitàAtleta"
    CurrentDb.Execute "delete * from Y_TempSelGaraLocalitàAtleta"
    DoCmd.OpenQuery ("cmdAggFlagPuntiValidiClSocietàRipristino")
    For i = 1 To NumGare
        DoCmd.OpenQuery ("cmdAccodaIdGaraLocalitàAtleta")
        DoCmd.OpenQuery ("cmdAccodaIdGaraLocalitàAtletaSel")
        CurrentDb.Execute "delete * from Y_TempGaraLocalitàAtleta"
    Next i
    DoCmd.OpenQuery ("cmdAggFlagPuntiValidiClSocietà")
    CurrentDb.Execute "delete * from Y_TempGaraLocalitàAtleta"
    CurrentDb.Execute "delete * from Y_TempSelGaraLocalitàAtleta"
End Sub
Sub AggFlagPuntiValidiClSocietàPerformance()
    DoCmd.SetWarnings False
    Dim i As Integer
    Dim NumGare As Integer

    NumGare = Forms!LocalitàDati!MaxGareAtleta
    CurrentDb.Execute "delete * from Y_TempGaraLocalitàAtleta"
    CurrentDb.Execute "delete * from Y_TempSelGaraLocalitàAtleta"
    DoCmd.OpenQuery ("cmdAggFlagPuntiValidiClSocietàPerformanceRipristino")
    For i = 1 To NumGare
        DoCmd.OpenQuery ("cmdAccodaIdGaraLocalitàAtletaPerformance")
        DoCmd.OpenQuery ("cmdAccodaIdGaraLocalitàAtletaSel")
        CurrentDb.Execute "delete * from Y_TempGaraLocalitàAtleta"
    Next i
    DoCmd.OpenQuery ("cmdAggFlagPuntiValidiClSocietàPerformance")
    CurrentDb.Execute "delete * from Y_TempGaraLocalitàAtleta"
    CurrentDb.Execute "delete * from Y_TempSelGaraLocalitàAtleta"
End Sub
Function UltimaDataStagione()
    'Dim DataLocalita As ultimadatalocalita
    Dim QdfStorico As Object
    Dim RcsStorico As Object
    Set QdfStorico = CurrentDb.QueryDefs("QryUltimaGaraStagione")
    Set RcsStorico = QdfStorico.OpenRecordset()
    'With DataLocalita
        '.UltimaDataStagione = RcsStorico!DataGara
        '.UltimaLocalita = RcsStorico!Località
    'End With
    UltimaDataStagione = RcsStorico!DataGara 'DataLocalita
    Set QdfStorico = Nothing
    Set RcsStorico = Nothing
End Function
Sub classificaSocietaConFiltroGareStaffette(Turno, Optional Sesso = 0, Optional NumGareM = 1000, Optional NumGareF = 1000)
    On Error GoTo err_classificaSocietaConFiltroGareStaffette
    Dim qdfSelClassifica As Object
    Dim rcsSelClassifica As Object
    Dim i As Integer
    Dim NumGare As Integer

    Const sqlAccodaClassifica As String = "INSERT INTO ClassificaSocietà ( CodSocietà, IdLocalità, Punteggio, IdFascia ) " & _
                                           "SELECT ClassificaSocietaTemp.CodSocietà, ClassificaSocietaTemp.IdLocalità, Sum(ClassificaSocietaTemp.Punteggio) AS Punti, ClassificaSocietaTemp.IdFascia " & _
                                           "FROM ClassificaSocietaTemp " & _
                                           "GROUP BY ClassificaSocietaTemp.CodSocietà, ClassificaSocietaTemp.IdLocalità, ClassificaSocietaTemp.IdFascia"
    Const sqlAccodaClassificaFiltro As String = "INSERT INTO ClassificaSocietaTemp " & _
                                        "SELECT ClassificaSocietaTempFiltro.* " & _
                                        "FROM ClassificaSocietaTempFiltro"
    Const sqlAccodaClassificaFiltroMP As String = "INSERT INTO ClassificaSocietaTemp " & _
                                        "SELECT ClassificaSocietaTempFiltroMP.* " & _
                                        "FROM ClassificaSocietaTempFiltroMP"

    'CurrentDb.Execute ("delete * from ClassificaSocietaTemp")
    CurrentDb.Execute ("delete * from ClassificaSocietaTempFiltro")
    CurrentDb.Execute ("delete * from ClassificaSocietaTempFiltroMP")
    If Sesso = 0 Then
        If Not Forms!LocalitàDati!LimiteSingolaGara Then
            Set qdfSelClassifica = CurrentDb.QueryDefs("qrySelClSocietaStaffette")
        Else
            Set qdfSelClassifica = CurrentDb.QueryDefs("qrySelClSocietaMPStaffette")
        End If
        qdfSelClassifica.Parameters("Forms!ImpostaLocalitàMeeting!CercaLocalità") = Forms!ImpostaLocalitàMeeting!CercaLocalità
        qdfSelClassifica.Parameters("Forms!LocalitàDati!TipoCampionato") = Forms!LocalitàDati!TipoCampionato
        qdfSelClassifica.Parameters("TurnoImp") = Turno
        qdfSelClassifica.Parameters("SessoImp") = "M"
        NumGare = NumGareM
        For i = 1 To NumGare
            qdfSelClassifica.Execute
            CurrentDb.Execute sqlAccodaClassificaFiltro
            CurrentDb.Execute sqlAccodaClassificaFiltroMP
            CurrentDb.Execute ("delete * from ClassificaSocietaTempFiltro")
            CurrentDb.Execute ("delete * from ClassificaSocietaTempFiltroMP")
        Next i
        qdfSelClassifica.Parameters("SessoImp") = "F"
        NumGare = NumGareF
        For i = 1 To NumGare
            qdfSelClassifica.Execute
            CurrentDb.Execute sqlAccodaClassificaFiltro
            CurrentDb.Execute sqlAccodaClassificaFiltroMP
            CurrentDb.Execute ("delete * from ClassificaSocietaTempFiltro")
            CurrentDb.Execute ("delete * from ClassificaSocietaTempFiltroMP")
        Next i
        qdfSelClassifica.Parameters("SessoImp") = "Z"
        NumGare = NumGareM
        For i = 1 To NumGare
            qdfSelClassifica.Execute
            CurrentDb.Execute sqlAccodaClassificaFiltro
            CurrentDb.Execute sqlAccodaClassificaFiltroMP
            CurrentDb.Execute ("delete * from ClassificaSocietaTempFiltro")
            CurrentDb.Execute ("delete * from ClassificaSocietaTempFiltroMP")
        Next i
    Else
        If Not Forms!LocalitàDati!LimiteSingolaGara Then
            Set qdfSelClassifica = CurrentDb.QueryDefs("qrySelClSocietaStaffette")
        Else
            Set qdfSelClassifica = CurrentDb.QueryDefs("qrySelClSocietaMPStaffette")
        End If
        qdfSelClassifica.Parameters("Forms!ImpostaLocalitàMeeting!CercaLocalità") = Forms!ImpostaLocalitàMeeting!CercaLocalità
        qdfSelClassifica.Parameters("Forms!LocalitàDati!TipoCampionato") = Forms!LocalitàDati!TipoCampionato
        qdfSelClassifica.Parameters("TurnoImp") = Turno
        qdfSelClassifica.Parameters("SessoImp") = "Z"
        NumGare = NumGareM
        For i = 1 To NumGare
            qdfSelClassifica.Execute
            CurrentDb.Execute sqlAccodaClassificaFiltro
            CurrentDb.Execute sqlAccodaClassificaFiltroMP
            CurrentDb.Execute ("delete * from ClassificaSocietaTempFiltro")
            CurrentDb.Execute ("delete * from ClassificaSocietaTempFiltroMP")
        Next i
    End If
exit_classificaSocietaConFiltroGareStaffette:
    On Error Resume Next
    CurrentDb.Execute "delete * from NumGarePerMedia"
    CurrentDb.Execute "Delete * from MedaglieClassificaSocieta"
    'CurrentDb.Execute ("delete * from ClassificaSocietaTemp")
    CurrentDb.Execute ("delete * from ClassificaSocietaTempFiltro")
    CurrentDb.Execute ("delete * from ClassificaSocietaTempFiltroMP")
    CurrentDb.Execute ("delete * from ClassificaSocietaTempFiltroGaraCat")
    Set qdfSelClassifica = Nothing
    Exit Sub
err_classificaSocietaConFiltroGareStaffette:
    GestisciErrore "classificaSocietaConFiltroGareStaffette"   ' revisione: messaggio + registro + ripristino avvisi (era: MsgBox Err.Description)
    Resume exit_classificaSocietaConFiltroGareStaffette
End Sub
Sub agg_Medaglie_Media_ClSocConFiltro(Turno)
    CurrentDb.Execute "Delete * from MedaglieClassificaSocieta"
    Dim qdfAccodaMedaglie As Object
    Set qdfAccodaMedaglie = CurrentDb.QueryDefs("CmdAccodaMedaglieClassificaSocietaConFiltro")
    qdfAccodaMedaglie.Parameters("TurnoImp") = Turno
    qdfAccodaMedaglie.Execute
    DoCmd.OpenQuery "cmdAggMedaglieClassificaSocieta"
    CurrentDb.Execute "delete * from NumGarePerMedia"
    DoCmd.OpenQuery "cmdAccodaNumGarePerMediaConFiltro"
    DoCmd.OpenQuery "cmdAggNumgarePerMedia"
exit_agg_Medaglie_Media_ClSocConFiltro:
    On Error Resume Next
    CurrentDb.Execute "delete * from NumGarePerMedia"
    CurrentDb.Execute "Delete * from MedaglieClassificaSocieta"
    Set qdfAccodaMedaglie = Nothing
    Exit Sub
err_agg_Medaglie_Media_ClSocConFiltro:
    GestisciErrore "agg_Medaglie_Media_ClSocConFiltro"   ' revisione: messaggio + registro + ripristino avvisi (era: MsgBox Err.Description)
    Resume exit_agg_Medaglie_Media_ClSocConFiltro
End Sub
Sub AggPrimatoInMeetingIscrizioni()
    DoCmd.SetWarnings False
    DoCmd.OpenQuery "cmdAggRecMO"
    DoCmd.OpenQuery "cmdAggRecEu"
    DoCmd.OpenQuery "cmdAggRecIt"
End Sub
Function CompilaProgrammaGare()
    Dim cmd As Object
    Dim RcsGareLocalità As Object
    Dim RcsProgrammaG As Object
    Set RcsProgrammaG = CreateObject("ADODB.Recordset")   ' late binding (era: As New ADODB.Recordset)
    Dim i As Integer
    Dim GaraNum As Integer
    Dim Gara As String
    Dim Turno As Integer
    Dim Staffetta As Boolean
    Dim Sesso As String
    Dim SessoTxt As String
    Dim Progressivo As Integer
    Dim IdGaraTemp As String
    Dim Categoria As String
    Dim DescCategorieRaggruppate As String
    Dim IdGaraLocalita As Long

    RcsProgrammaG.Open "ProgrammaGare", CurrentProject.Connection, adOpenForwardOnly, adLockOptimistic
    Set cmd = CurrentDb.QueryDefs("QGareLocalità2")
    cmd.Parameters("Forms!ImpostaLocalitàMeeting!CercaLocalità") = Forms!ImpostaLocalitàMeeting!CercaLocalità
    Set RcsGareLocalità = cmd.OpenRecordset()
    CurrentDb.Execute "delete * from programmaGare;"
    Progressivo = 1
    Do Until RcsGareLocalità.EOF
        IdGaraTemp = RcsGareLocalità!IdGara
        Turno = RcsGareLocalità!Turno
        Gara = RcsGareLocalità!Descgara
        Staffetta = RcsGareLocalità!Staffetta
        Sesso = RcsGareLocalità!Sesso
        If RcsGareLocalità!Mistaffetta Then
            Gara = Gara & "(mista)"
        End If
        If RcsGareLocalità!Livello = "F" Then
            Gara = Gara & "(*)"
        End If
        RcsGareLocalità.MoveNext
        If Not RcsGareLocalità.EOF Then
            Do While RcsGareLocalità!IdGara = IdGaraTemp And RcsGareLocalità!Turno = Turno
                If RcsGareLocalità!Sesso <> Sesso Then
                    Sesso = Sesso & "/" & RcsGareLocalità!Sesso
                End If
                RcsGareLocalità.MoveNext
                If RcsGareLocalità.EOF Then
                    Exit Do
                End If
            Loop
        End If
        If Sesso = "F/M" Or Sesso = "F/M" Or Sesso = "Z" Then
            SessoTxt = ""
        Else
            SessoTxt = "(" & Sesso & ")"
        End If
        RcsProgrammaG.AddNew
        RcsProgrammaG!Turno = Turno
        RcsProgrammaG!GaraNum = Progressivo
        RcsProgrammaG!Staffetta = Staffetta
        RcsProgrammaG!Descgara = Gara & SessoTxt
        RcsProgrammaG!IdGara = IdGaraTemp
        RcsProgrammaG.Update
        Progressivo = Progressivo + 1
    Loop
    RcsGareLocalità.Close
    RcsProgrammaG.Close
    'QdfGareLocalità.Close
End Function
Function CompilaProgrammaGareOld()
    Dim cmd As Object
    Dim RcsGareLocalità As Object
    Dim RcsProgrammaG As Object
    Set RcsProgrammaG = CreateObject("ADODB.Recordset")   ' late binding (era: As New ADODB.Recordset)
    Dim i As Integer
    Dim GaraNum As Integer
    Dim Gara As String
    Dim Turno As Integer
    Dim Staffetta As Boolean
    Dim Sesso As String
    Dim SessoTxt As String
    Dim Progressivo As Integer
    Dim IdGaraTemp As String
    Dim Categoria As String
    Dim DescCategorieRaggruppate As String
    Dim IdGaraLocalita As Long

    RcsProgrammaG.Open "ProgrammaGare", CurrentProject.Connection, adOpenForwardOnly, adLockOptimistic
    Set cmd = CurrentDb.QueryDefs("QGareLocalità2")
    cmd.Parameters("Forms!ImpostaLocalitàMeeting!CercaLocalità") = Forms!ImpostaLocalitàMeeting!CercaLocalità
    Set RcsGareLocalità = cmd.OpenRecordset()
    CurrentDb.Execute "delete * from programmaGare;"
    Progressivo = 1
    Do Until RcsGareLocalità.EOF
        IdGaraTemp = RcsGareLocalità!IdGara
        Turno = RcsGareLocalità!Turno
        Gara = RcsGareLocalità!Descgara
        Staffetta = RcsGareLocalità!Staffetta
        Sesso = RcsGareLocalità!Sesso
        If RcsGareLocalità!Mistaffetta Then
            Gara = Gara & "(mista)"
        End If
        If RcsGareLocalità!Livello = "F" Then
            Gara = Gara & "(*)"
        End If
        RcsGareLocalità.MoveNext
        Do While RcsGareLocalità!IdGara = IdGaraTemp
            RcsGareLocalità.MoveNext
            If RcsGareLocalità.EOF Then
                Exit Do
            End If
        Loop
        RcsProgrammaG.AddNew
        RcsProgrammaG!Turno = Turno
        RcsProgrammaG!GaraNum = Progressivo
        RcsProgrammaG!Staffetta = Staffetta
        RcsProgrammaG!Descgara = Gara & SessoTxt
        RcsProgrammaG!IdGara = IdGaraTemp
        RcsProgrammaG.Update
        Progressivo = Progressivo + 1
    Loop
    RcsGareLocalità.Close
    RcsProgrammaG.Close
    'QdfGareLocalità.Close
End Function
Function ApriTabStaffette()
    DoCmd.OpenTable "staffette", acViewNormal, acReadOnly
End Function
Sub CollegaSingolaTabella(nomeTabella As String)
    Dim fs As Object
    Dim TestDatabase As String

    Set fs = CreateObject("scripting.filesystemobject")
    TestDatabase = fs.GetFileName(mID((CurrentDb.TableDefs(nomeTabella).Connect), 11))
    CurrentDb.TableDefs(nomeTabella).Connect = ";database=" & PercorsoDatabase & TestDatabase
    CurrentDb.TableDefs(nomeTabella).RefreshLink
End Sub
Sub AzzeraPunteggiClassificaProporzionale(Optional completo As Integer = 0)
    DoCmd.SetWarnings False
    If completo = 0 Then
        DoCmd.OpenQuery "cmdCreaTabellaPunteggiValidi"
    Else
        DoCmd.OpenQuery "cmdCreaTabellaPunteggiValidiTot"
    End If
    DoCmd.OpenQuery "cmdAggPunteggiLimitePiazzamento"
End Sub
Sub AzzeraPunteggiClassificaLimiteFisso(Optional completo As Integer = 0)
    DoCmd.SetWarnings False
    If completo = 0 Then
        DoCmd.OpenQuery "cmdAggPunteggiLimitePiazzamentoLimiteFisso"
    Else
        DoCmd.OpenQuery "cmdAggPunteggiLimitePiazzamentoLimiteFissoTot"
    End If
End Sub
Sub AzzeraPunteggiClassificaProporzionaleStaffette(Optional completo As Integer = 0)
    DoCmd.SetWarnings False
    If completo = 0 Then
        DoCmd.OpenQuery "cmdCreaTabellaPunteggiValidiStaffette"
    Else
        DoCmd.OpenQuery "cmdCreaTabellaPunteggiValidiStaffetteTot"
    End If
    DoCmd.OpenQuery "cmdAggPunteggiLimitePiazzamentoStaffette"
End Sub
Function ClassificaSommaPuntiTab()
    Dim risposta As Integer
    Dim NomeFile As String
    Dim NomeFileModello As String
    Dim Percorso As String
    Dim NomeTab As String

    Call AggFlagPuntiValidiClSocietà
    Percorso = PercorsoDatabase & "AppoggioFile\"
    NomeFile = Replace(Forms!LocalitàDati!Località, ".", "")
    NomeFile = Replace(NomeFile, "'", "")
    NomeFile = Replace(NomeFile, " ", "")
    NomeFile = Replace(NomeFile, """", "")
    NomeFile = Replace(NomeFile, "/", "-")
    NomeFile = Replace(NomeFile, "\", "-")
    NomeFile = Percorso & Format(NomeFile, ">") & "_TotPuntiTab.xls"
    On Error GoTo err_ClassificaSommaPuntiTab_fileAperto
    If Dir(NomeFile) <> "" Then
        Kill NomeFile
    End If
    NomeFileModello = PercorsoDatabase & "modelli\" & "TotPuntiTab.xls"
    FileCopy NomeFileModello, NomeFile
    DoCmd.TransferSpreadsheet acExport, acSpreadsheetTypeExcel9, "TopTenTabMasterF", NomeFile
    DoCmd.TransferSpreadsheet acExport, acSpreadsheetTypeExcel9, "TopTenTabMasterM", NomeFile
    DoCmd.TransferSpreadsheet acExport, acSpreadsheetTypeExcel9, "TopTenTabAgonistiF", NomeFile
    DoCmd.TransferSpreadsheet acExport, acSpreadsheetTypeExcel9, "TopTenTabAgonistiM", NomeFile
    MsgBox "Attenzione!!!. Le classifiche SOMMA DE PUNTI TABELLARI sono state salvate all'interno del seguente percorso" & PercorsoDatabase & "AppoggioFile\...", vbInformation + vbOKOnly, "Percorso di salvataggio"
    MyShell Chr$(34) & NomeFile & Chr$(34), 1, 0
exit_ClassificaSommaPuntiTab:
    On Error Resume Next
    Exit Function
err_ClassificaSommaPuntiTab_fileAperto:
    MsgBox "ATTENZIONE!!!" & vbCrLf & vbCrLf & "Probabilmente il file di excel risulta già aperto" _
    & vbCrLf & "CHIUDERE IL FILE PRIMA DELLA NUOVA ESPORTAZIONE", vbInformation + vbOKOnly, "File Aperto"
    Resume exit_ClassificaSommaPuntiTab
End Function
Sub AggPuntiTabAgonisti(Optional Messaggio As Integer = 0)
    DoCmd.SetWarnings False
    If Messaggio = 0 Then
        DoCmd.OpenQuery "cmdResetPuntiTabAgonisti"
        DoCmd.OpenQuery "QryPunteggioFina"
    Else
        DoCmd.OpenQuery "cmdResetPuntiTabAgonistiSingolaGara"
        DoCmd.OpenQuery "QryPunteggioFinaSingolaGara"
    End If
End Sub
Function Punti100()
    Dim risposta As Integer
    Dim NomeFile As String
    Dim NomeFileModello As String
    Dim Percorso As String
    Dim NomeTab As String

    Percorso = PercorsoDatabase & "AppoggioFile\"
    NomeFile = Replace(Forms!LocalitàDati!Località, ".", "")
    NomeFile = Replace(NomeFile, "'", "")
    NomeFile = Replace(NomeFile, " ", "")
    NomeFile = Replace(NomeFile, """", "")
    NomeFile = Replace(NomeFile, "/", "-")
    NomeFile = Replace(NomeFile, "\", "-")
    NomeFile = Percorso & Format(NomeFile, ">") & "_Punti100.xls"
    On Error GoTo err_Punti100_fileAperto
    If Dir(NomeFile) <> "" Then
        Kill NomeFile
    End If
    NomeFileModello = PercorsoDatabase & "modelli\" & "Punti100.xls"
    FileCopy NomeFileModello, NomeFile
    DoCmd.TransferSpreadsheet acExport, acSpreadsheetTypeExcel9, "qryPunti100", NomeFile
    'MsgBox "Attenzione!!!. Le classifiche SOMMA DE PUNTI TABELLARI sono state salvate all'interno del seguente percorso" & PercorsoDatabase & "AppoggioFile\...", vbInformation + vbOKOnly, "Percorso di salvataggio"
    MyShell Chr$(34) & NomeFile & Chr$(34), 1, 0
exit_Punti100:
    On Error Resume Next
    Exit Function
err_Punti100_fileAperto:
    MsgBox "ATTENZIONE!!!" & vbCrLf & vbCrLf & "Probabilmente il file di excel risulta già aperto" _
    & vbCrLf & "CHIUDERE IL FILE PRIMA DELLA NUOVA ESPORTAZIONE", vbInformation + vbOKOnly, "File Aperto"
    Resume exit_Punti100
End Function
Function TempoGaradaIscrizione()
    Dim risposta As Integer
    If SysCmd(acSysCmdGetObjectState, acForm, "ImpostaLocalitàMeeting") = acObjStateOpen Then
        risposta = MsgBox("CONFERMI IL CARICAMENTO DEI TEMPI GARA DALLE ISCRIZIONI", vbInformation + vbYesNo + vbDefaultButton1, "Avviso")
        If risposta = vbYes Then
            DoCmd.SetWarnings False
            DoCmd.OpenQuery "cmdAggTempoGaraConTempoiscrizione"
        End If
    End If
End Function
Function ProgrammaPerSocieta()
    Dim DocName As String
    DocName = "IscrizioniPerSocietà"
    DoCmd.OpenReport DocName, acViewPreview
End Function
Function IscrizioniToExcel(NomeSocieta As String)
    Dim risposta As Integer
    Dim NomeFile As String
    Dim NomeFileModello As String
    Dim Percorso As String
    Dim StringaComando As String

    DoCmd.SetWarnings False
    NomeFile = Replace(Forms!ImpostaLocalitàMeeting!CercaLocalità.Column(1), ".", "")
    NomeFile = Replace(NomeFile, "'", "")
    NomeFile = Replace(NomeFile, " ", "")
    NomeFile = Replace(NomeFile, """", "")
    NomeFile = Replace(NomeFile, "/", "-")
    NomeFile = Replace(NomeFile, "\", "-")
    NomeFile = NomeFile & "_Iscrizioni_" & NomeSocieta
    NomeFile = PercorsoDatabase & "Appoggiofile\" & NomeFile
    NomeFile = NomeFile & ".xls"
    If Dir(NomeFile) <> "" Then
        Kill NomeFile
    End If
    NomeFileModello = PercorsoDatabase & "modelli\IscrizioniExcel_ori.xls"
    FileCopy NomeFileModello, NomeFile
    DoCmd.TransferSpreadsheet acExport, acSpreadsheetTypeExcel9, "qryIscrizioniExcel", NomeFile
    MsgBox "Attenzione!!!. Il programma gare formato xls è stato salvato all'interno della seguente percorso" & PercorsoDatabase & "AppoggioFile\...", vbInformation + vbOKOnly, "Percorso di salvataggio"
    MyShell Chr$(34) & NomeFile & Chr$(34), 1, 0
    Exit Function
err_IscrizioniToExcel_fileAperto:
    MsgBox "ATTENZIONE!!!" & vbCrLf & vbCrLf & "Probabilmente il file di excel risulta già aperto" _
    & vbCrLf & "CHIUDERE IL FILE PRIMA DELLA NUOVA ESPORTAZIONE", vbInformation + vbOKOnly, "File Aperto"
End Function
Sub InizioStagioneReset()
    Dim MiaAreaLavoro As Object
    Dim dbs As Object
    Set MiaAreaLavoro = DBEngine.Workspaces(0)
    'If Comitato = "FIN" Then
        Set dbs = MiaAreaLavoro.OpenDatabase("MeetingDatiFin")
    'Else
        'Set dbs = MiaAreaLavoro.OpenDatabase("MeetingDatiUisp")
    'End If

    'If Comitato = "Fin" Then
        CurrentDb.Execute "DELETE * FROM MeetingAtleti WHERE MeetingAtleti.CodiceAtleta<>""000000"""
        dbs.Execute "ALTER TABLE MeetingAtleti ALTER COLUMN IdAtleta COUNTER(2,1)"
        DoCmd.SetWarnings False
        DoCmd.OpenQuery "cmdCreaSocietaTemp"
        DoCmd.SetWarnings True
        CurrentDb.Execute "DELETE * FROM Società"
        dbs.Execute "ALTER TABLE Società ALTER COLUMN IdSocietà COUNTER(1,1)"
        CurrentDb.Execute "INSERT INTO società SELECT SocietaTemp.* FROM SocietaTemp ORDER BY SocietaTemp.CodSocietà"
        CurrentDb.Execute "UPDATE Società SET Società.CodSocietà = ""X"" & [IdSocietà] WHERE Società.CodSocietà Like ""x*"""
        DoCmd.DeleteObject acTable, "societaTemp"
    'End If
End Sub
Function EsportaFedernuoto(Optional ByVal Tipo As Integer = 1, Optional ByVal NomeFile As String = "")
    Dim nomeBase As String
    Dim NomeFileScarti As String
    Dim Percorso As String
    Dim cmdAggProgressivo As Object
    Dim rcsProgressivo As Object
    Set rcsProgressivo = CreateObject("ADODB.Recordset")   ' late binding (era: As New ADODB.Recordset)
    Dim cmdScarti As Object
    Set cmdScarti = CreateObject("ADODB.Command")   ' late binding (era: As New ADODB.Command)
    Dim rcsScarti As Object
    Set rcsScarti = CreateObject("ADODB.Recordset")   ' late binding (era: As New ADODB.Recordset)
    Dim recordScarti As String
    Dim TestoMessaggio As String
    Dim lunghezza As Integer
    Dim Differenza As Integer
    Dim risposta As Integer
    Dim StringaComando As String
    Dim CodiceGaraTemp As String
    Dim CategoriaGaraTemp As String
    Dim SessoGaraTemp As String
    Dim CodSocietàTemp As String
    Dim i As Integer
    Dim sqlTxt As String
    Dim numeroErrore As Long
    Dim descrizioneErrore As String
    Dim FileCreato As Boolean

On Error GoTo err_EsportaFedernuoto
    DoCmd.SetWarnings False
    If Forms!inizio!Comitato = "FIN" Then
        DoCmd.OpenQuery "cmdAggStaffetteNonEsportabili"
        DoCmd.OpenQuery "cmdAggStaffetteEsportabili"
    Else
        DoCmd.OpenQuery "cmdAggStaffetteEsportabiliTutte"
    End If
    DoCmd.OpenQuery "cmdAggTipoCrono"
    EnsureEsportazioneCsvCampiUisp
    CurrentDb.Execute "delete * from EsportazioneCsv"
    Set cmdAggProgressivo = CreateObject("ADODB.Command")
    cmdAggProgressivo.CommandText = "qryAggProgStaffFedernuto"
    cmdAggProgressivo.ActiveConnection = CurrentProject.Connection
    cmdAggProgressivo.CommandType = adCmdTable
    cmdAggProgressivo.Parameters("[forms]![ImpostaLocalitàMeeting]![CercaLocalità]") = Forms!ImpostaLocalitàMeeting!CercaLocalità
    rcsProgressivo.Open cmdAggProgressivo, , adOpenKeyset, adLockOptimistic
    Do Until rcsProgressivo.EOF
        CodiceGaraTemp = rcsProgressivo!IdGara
        CodSocietàTemp = rcsProgressivo!CodSocietà
        CategoriaGaraTemp = rcsProgressivo!CategoriaStaffetta
        SessoGaraTemp = rcsProgressivo!Sesso

        i = 1
        Do While CodSocietàTemp = rcsProgressivo!CodSocietà And CodiceGaraTemp = rcsProgressivo!IdGara And CategoriaGaraTemp = rcsProgressivo!CategoriaStaffetta And SessoGaraTemp = rcsProgressivo!Sesso
            rcsProgressivo!ProgressivoSocietà = i
            i = i + 1
            rcsProgressivo.MoveNext
            If rcsProgressivo.EOF Then
                Exit Do
            End If
        Loop
    Loop
    rcsProgressivo.Close
    Set rcsProgressivo = Nothing
    Set cmdAggProgressivo = Nothing
    DoCmd.OpenQuery "cmdAggSqualifichePassaggi" 'aggiornamento flag squalifica nei passaggi per gare individuali
    If Forms!inizio!Comitato = "FIN" And (Tipo = 1 Or Tipo = 3) Then
        DoCmd.OpenQuery "cmdEsportaPerFedernuotoAggIscrittiOnLine"
        CurrentDb.Execute "delete * from SessoGaraPFin"
        DoCmd.OpenQuery "cmdAccodaSessoGaraPFin" 'accoda selezione per idgaralocalità, sesso, tipo atleta con il valore del campo SessoGaraPFin
        DoCmd.OpenQuery "cmdAggMeetingIscrizioniSessoGaraPFin" 'aggiorna SessoGaraPFin per le righe di meetingiscrizioni vuote
        If Tipo = 3 Then
            DoCmd.OpenQuery "cmdEsportaPerFedernuotoCT"
        Else
            DoCmd.OpenQuery "cmdEsportaPerFedernuoto"
        End If
        If Tipo <> 3 Then
            DoCmd.OpenQuery "cmdEsportaPerFedernuotoPassaggi"
            DoCmd.OpenQuery "cmdEsportaStaffettePerFedernuoto"
            DoCmd.OpenQuery "cmdAggiornaStaffettistiPerFedernuoto" 'aggiorna la riga dei passagi con i dati degli staffettisti (anche lo stato di squalifica)
            DoCmd.OpenQuery "cmdAggiornaStaffettistiNulliPerFedernuoto"
            DoCmd.OpenQuery "cmdAzzerraPassaggiAnomali"
        End If
    Else
        ' UISP: riutilizza la stessa tabella temporanea e completa l'esportazione
        ' con passaggi individuali e staffette nel tracciato ufficiale.
        DoCmd.OpenQuery "cmdEsportaPerFedernuotoRisultatiPerIscrizioni"
        AccodaPassaggiUISP
        DoCmd.OpenQuery "cmdEsportaStaffettePerFedernuoto"
        DoCmd.OpenQuery "cmdAggiornaStaffettistiPerFedernuoto"
        DoCmd.OpenQuery "cmdAggiornaStaffettistiNulliPerFedernuoto"
        DoCmd.OpenQuery "cmdAzzerraPassaggiAnomali"
        AggiornaCartelliniUISP
    End If
    DoCmd.OpenQuery "cmdAggPiazzEsportazioneCsvNonValidi"
    If Forms!inizio!Comitato <> "FIN" Then
        ' La registrazione collega ogni risultato alla gara UISP nel programma.
        CodificaGareUISP
    End If
    Percorso = PercorsoDatabase & "AppoggioFile\"
    If Dir(Percorso, vbDirectory) = "" Then
        MkDir (Percorso)
    End If
    nomeBase = Replace(Forms!ImpostaLocalitàMeeting!CercaLocalità.Column(1), ".", "")
    nomeBase = Replace(nomeBase, "'", "")
    nomeBase = Replace(nomeBase, " ", "")
    nomeBase = Replace(nomeBase, """", "")
    nomeBase = Replace(nomeBase, "/", "-")
    nomeBase = Replace(nomeBase, "\", "-")
    If NomeFile = "" Then
        NomeFile = Percorso & nomeBase & ".csv"
    End If
    If Tipo = 1 Or Tipo = 3 Then
        If NomeFile = "" Then
            NomeFile = Percorso & nomeBase & ".csv"
        End If
        NomeFileScarti = Percorso & nomeBase & "_scartiCSV.txt"
        On Error Resume Next
        Kill NomeFile
        On Error GoTo err_EsportaFedernuoto
        'DoCmd.TransferText acExportDelim, "EsportaFinCsv", "EsportazionePerFedernuoto", NomeFile
        EsportaCsvRisultati NomeFile
        If Len(Dir$(NomeFile)) = 0 Then
            Err.Raise vbObjectError + 742, "EsportaFedernuoto", _
                      "Il file CSV non risulta creato nel percorso: " & NomeFile
        End If
        If FileLen(NomeFile) = 0 Then
            Err.Raise vbObjectError + 743, "EsportaFedernuoto", _
                      "Il file CSV e' stato creato ma risulta vuoto: " & NomeFile
        End If
        FileCreato = True
        If Forms!inizio!Comitato = "FIN" Then 'se archivio diverso da fin non controllo gli ascarti per codici provvisori
            CurrentDb.Execute "Delete * from ScartiEspFedernuoto"
            DoCmd.OpenQuery "cmdScartiEspFedernuoto"
            DoCmd.OpenQuery "cmdScartiEspFedernuoto_provvisori"
            rcsScarti.Open "ScartiEspFedernuoto", CurrentProject.Connection
            If Not rcsScarti.EOF Then
                Open NomeFileScarti For Output As #1
                Print #1, "ELENCO DEI RECORD SCARTATI DALL'ESPORTAZIONE DATI PER FEDERNUOTO"
                Print #1, ""
                Print #1, ""
                Print #1, "Gli scarti sono causati da:"
                Print #1, " - Codici Atleta Provvisori"
                Print #1, " - Codici Società Provvisori"
                Print #1, " - Codice Gara inesistente"
                Print #1, ""
                Print #1, ""
                Print #1, "--------------------------------------------------------------------------------------------------------"
                Print #1, "C.Atleta  Atleta                         Anno Gara              Tempo G. C.Societa Societa      "
                Print #1, "--------------------------------------------------------------------------------------------------------"
               Do Until rcsScarti.EOF
                    lunghezza = Len(rcsScarti!CodiceAtleta)
                    Differenza = Forms!Parametri!LunghezzaCodice - lunghezza
                    recordScarti = rcsScarti!CodiceAtleta & String(Differenza, " ") & " "
                    lunghezza = Len(rcsScarti!AtletaTxt)
                    If lunghezza > 30 Then
                        Differenza = 0
                    Else
                        Differenza = 30 - lunghezza
                    End If
                    recordScarti = recordScarti & rcsScarti!AtletaTxt & String(Differenza, " ") & " "
                    If Not rcsScarti!Staffetta Then
                        Differenza = 4 - Len(rcsScarti!AnnoNascita)
                        recordScarti = recordScarti & String(Differenza, " ") & rcsScarti!AnnoNascita & " "
                    Else
                        Differenza = 4 - Len(rcsScarti!Categoria)
                        recordScarti = recordScarti & String(Differenza, " ") & rcsScarti!Categoria & " "
                    End If
                    lunghezza = Len(rcsScarti!Gara)
                    If lunghezza > 15 Then
                        Differenza = 0
                    Else
                        Differenza = 15 - lunghezza
                    End If
                    recordScarti = recordScarti & rcsScarti!Gara & String(Differenza, " ") & " "
                    Differenza = 10 - Len(rcsScarti!TempoGaraTxt)
                    recordScarti = recordScarti & String(Differenza, " ") & rcsScarti!TempoGaraTxt & " "
                    lunghezza = Len(rcsScarti!CodSocietà)
                    Differenza = Forms!Parametri!LunghezzaCodice - lunghezza
                    recordScarti = recordScarti & rcsScarti!CodSocietà & String(Differenza, " ") & " "
                    recordScarti = recordScarti & rcsScarti!NomeSocietà & " "
                    Print #1, recordScarti
                    recordScarti = ""
                    rcsScarti.MoveNext
                Loop
                Close #1
                rcsScarti.Close
                Set rcsScarti = Nothing
                TestoMessaggio = "IL FILE DI ESPORTAZIONE PER FEDERNUOTO E' STATO SALVATO ALL'INTERNO DEL SEGUENTE PERCORSO " & NomeFile
                TestoMessaggio = TestoMessaggio & vbCrLf & vbCrLf
                TestoMessaggio = TestoMessaggio & "IL TRASFERIMENTO PRESENTA DEI RECORD SCARTATI CONSULTABILI APRENDO IL FILE: " & NomeFileScarti
                MsgBox TestoMessaggio, vbInformation + vbOKOnly, "Avviso"
                StringaComando = "Notepad.exe " & NomeFileScarti
                risposta = Shell(StringaComando, vbNormalFocus)
            Else
                TestoMessaggio = "IL FILE DI ESPORTAZIONE PER FEDERNUOTO E' STATO SALVATO ALL'INTERNO DEL SEGUENTE PERCORSO " & NomeFile
                MsgBox TestoMessaggio, vbInformation + vbOKOnly, "Avviso"
            End If
        Else
            TestoMessaggio = "IL FILE DI ESPORTAZIONE PER FEDERNUOTO E' STATO SALVATO ALL'INTERNO DEL SEGUENTE PERCORSO " & NomeFile
            MsgBox TestoMessaggio, vbInformation + vbOKOnly, "Avviso"
        End If
    ElseIf Tipo = 2 Then
        If NomeFile = "" Then
            NomeFile = Percorso & nomeBase & "_perSocieta.csv"
        End If
        DoCmd.TransferText acExportDelim, "EsportaCsvDbSocietà", "EsportazionePerDBSocietà", NomeFile
        TestoMessaggio = "IL FILE DI ESPORTAZIONE PER FEDERNUOTO E' STATO SALVATO ALL'INTERNO DEL SEGUENTE PERCORSO " & NomeFile
        MsgBox TestoMessaggio, vbInformation + vbOKOnly, "Avviso"
    End If
exit_EsportaFedernuoto:
    On Error Resume Next
    Close #1
    CurrentDb.Execute "Delete * from ScartiEspFedernuoto"
    CurrentDb.Execute "delete * from SessoGaraPFin"
    rcsProgressivo.Close
    Set rcsProgressivo = Nothing
    Set cmdAggProgressivo = Nothing
    rcsScarti.Close
    Set rcsScarti = Nothing
    CurrentDb.Execute "delete * from EsportazioneCsv"
    DoCmd.SetWarnings True
    DoCmd.Echo True
    DoCmd.Hourglass False
    Exit Function
err_EsportaFedernuoto:
    numeroErrore = Err.Number
    descrizioneErrore = Err.Description
    EsportaFedernuoto = descrizioneErrore
    If Tipo <> 2 Then
        If FileCreato Then
            TestoMessaggio = "LA PROCEDURA DI ESPORTAZIONE NON SI E' CONCLUSA CORRETTAMENTE." & vbCrLf & _
                             "Il file e' stato creato in: " & NomeFile & vbCrLf & _
                             "Errore " & CStr(numeroErrore) & ": " & descrizioneErrore
        Else
            TestoMessaggio = "ESPORTAZIONE NON RIUSCITA: il file CSV non e' stato generato." & vbCrLf & _
                             "Percorso previsto: " & NomeFile & vbCrLf & _
                             "Errore " & CStr(numeroErrore) & ": " & descrizioneErrore
        End If
        MsgBox TestoMessaggio, vbExclamation + vbOKOnly, "Errore esportazione CSV"
    End If
    Resume exit_EsportaFedernuoto
End Function
' Riempie la tabella locale IndiceGare con le gare della manifestazione aperta.
' (27/12/2026: separata da CreaIndiceGare, cosi' la nuova pubblicazione la
' chiama anche da sola se l'elenco e' vuoto o di un'altra manifestazione: vedi
' modPubblicazioneWeb.DatiLocaliPronti). Non invia niente sul sito e non tocca
' gli avvisi di Access (SetWarnings), perche' puo' partire durante una stampa.
Public Sub RiempiElencoGare()
    Dim qdf As Object, prm As Object
    CurrentDb.Execute "delete * from IndiceGare"
    ' la query legge la manifestazione dalla maschera LocalitàDati: il
    ' riferimento si risolve con Eval, come in PubblicaGareV2
    Set qdf = CurrentDb.QueryDefs("cmdIndiceGare_01")
    For Each prm In qdf.Parameters
        prm.Value = Eval(prm.Name)
    Next prm
    qdf.Execute
    Call TogliGareSenzaIscritti                   ' le gare che nessuno disputera' non compaiono
    CurrentDb.Execute "cmdIndiceGare_03"          ' identificativo della gara (IdLink)
    mFirmaElencoGare = FirmaElencoGare()          ' per accorgersi dei cambiamenti successivi
End Sub

' Toglie da IndiceGare le gare che nessuno disputera' (27/12/2026).
'   1. Gare senza nessun iscritto (individuali) e senza nessuna squadra
'      (staffette): non compaiono online.
'   2. Gare individuali miste (GareLocalità.Sesso = "Z"): entrano nell'elenco con
'      due righe, F e M; se si e' iscritto un solo sesso si toglie l'altra.
' Restano sempre le finali e le semifinali (GareLocalità.Livello = F o S), che si
' riempiono solo dopo le eliminatorie.
' Finche' la manifestazione non ha nessun iscritto non si toglie niente: il
' programma si puo' pubblicare anche prima di caricare le iscrizioni.
' Se poi arriva un iscritto, la gara torna da sola alla pubblicazione successiva
' (vedi ElencoGareCambiato).
' Un errore qui non ferma la pubblicazione: si annota nel registro e l'elenco
' resta com'e'. Per escludere questa regola in emergenza commentare la riga
' "Call TogliGareSenzaIscritti" in RiempiElencoGare.
Private Sub TogliGareSenzaIscritti()
    Dim db As Object, rs As Object, gareLoc As String, iscritti As Long
    On Error GoTo errore
    Set db = CurrentDb
    ' gare della manifestazione aperta che seguono la regola (non finali ne' semifinali)
    gareLoc = "SELECT G.[IdGaraLocalità] FROM [GareLocalità] AS G WHERE G.[IdLocalità] = " & Forms![LocalitàDati]![IdLocalità] & _
              " AND (G.Livello Is Null OR G.Livello Not In ('F','S'))"

    ' nessun iscritto in tutta la manifestazione: iscrizioni ancora da caricare
    Set rs = db.OpenRecordset("SELECT Count(*) AS N FROM MeetingIscrizioni AS M INNER JOIN [GareLocalità] AS G " & _
             "ON M.[IdGaraLocalità] = G.[IdGaraLocalità] WHERE G.[IdLocalità] = " & Forms![LocalitàDati]![IdLocalità], 4)   ' 4 = sola lettura
    iscritti = Nz(rs!n, 0)
    rs.Close
    If iscritti = 0 Then Exit Sub

    ' 1. gare senza iscritti e senza squadre            (128 = dbFailOnError: tutto o niente)
    db.Execute "DELETE * FROM IndiceGare WHERE IndiceGare.[IdGaraLocalità] IN (" & gareLoc & ") " & _
               "AND NOT EXISTS (SELECT M.CodiceAtleta FROM MeetingIscrizioni AS M WHERE M.[IdGaraLocalità] = IndiceGare.[IdGaraLocalità]) " & _
               "AND NOT EXISTS (SELECT S.Registrazione FROM Staffette AS S WHERE S.[IdGaraLocalità] = IndiceGare.[IdGaraLocalità])", 128

    ' 2. gare individuali miste: riga F o M senza iscritti di quel sesso
    db.Execute "DELETE * FROM IndiceGare WHERE IndiceGare.Sesso In ('F','M') " & _
               "AND IndiceGare.[IdGaraLocalità] IN (" & gareLoc & " AND G.Sesso = 'Z' " & _
               "AND G.IdGara IN (SELECT D.IdGara FROM Distanze AS D WHERE D.Staffetta = False)) " & _
               "AND NOT EXISTS (SELECT M.CodiceAtleta FROM MeetingIscrizioni AS M INNER JOIN MeetingAtleti AS A ON M.CodiceAtleta = A.CodiceAtleta " & _
               "WHERE M.[IdGaraLocalità] = IndiceGare.[IdGaraLocalità] AND A.Sesso = IndiceGare.Sesso)", 128
    Exit Sub
errore:
    RegistraEvento "Nuoto.TogliGareSenzaIscritti", "Gare senza iscritti lasciate nell'elenco: " & Err.Description
End Sub

' "Firma" di gare, iscritti e squadre della manifestazione aperta: conteggi e
' somme che cambiano se si aggiunge, toglie o sposta una gara, un iscritto o una
' squadra (per le squadre anche se cambia la categoria). Non serve a leggere i
' dati, solo a capire se dall'ultima volta e' cambiato qualcosa. In caso di errore
' resta vuota (si annota nel registro).
Private Function FirmaElencoGare() As String
    Dim db As Object, rs As Object, condizione As String, sql(1 To 3) As String, i As Integer, j As Integer, Testo As String
    On Error GoTo errore
    Set db = CurrentDb
    condizione = " WHERE G.[IdLocalità] = " & Forms![LocalitàDati]![IdLocalità]
    Testo = Forms![LocalitàDati]![IdLocalità]
    sql(1) = "SELECT Count(*) AS N, Sum(G.Turno) AS A, Sum(G.Turno * G.GaraNum) AS B, Sum(Asc(G.Livello & ' ')) AS C " & _
             "FROM [GareLocalità] AS G" & condizione
    sql(2) = "SELECT Count(*) AS N, Sum(M.[IdGaraLocalità]) AS A, Sum(M.Registrazione) AS B " & _
             "FROM [GareLocalità] AS G INNER JOIN MeetingIscrizioni AS M ON G.[IdGaraLocalità] = M.[IdGaraLocalità]" & condizione
    sql(3) = "SELECT Count(*) AS N, Sum(S.[IdGaraLocalità]) AS A, Sum(S.Registrazione) AS B, " & _
             "Sum(Asc(S.CategoriaStaffetta & ' ') * 100 + Asc(Mid(S.CategoriaStaffetta & '  ', 2, 1))) AS C " & _
             "FROM [GareLocalità] AS G INNER JOIN Staffette AS S ON G.[IdGaraLocalità] = S.[IdGaraLocalità]" & condizione
    For i = 1 To 3
        Set rs = db.OpenRecordset(sql(i), 4)
        For j = 0 To rs.Fields.Count - 1
            Testo = Testo & "|" & Nz(rs.Fields(j).Value, 0)
        Next j
        rs.Close
    Next i
    FirmaElencoGare = Testo
    Exit Function
errore:
    RegistraEvento "Nuoto.FirmaElencoGare", "Controllo dei cambiamenti non riuscito: " & Err.Description
End Function

' True se gare, iscritti o squadre sono cambiati dall'ultima volta che
' l'elenco e' stato riempito (o se in questa sessione non lo e' ancora stato).
' La usano la pubblicazione classica (AggiornaElencoGare) e quella nuova
' (modPubblicazioneWeb.DatiLocaliPronti). Se il controllo non riesce (firma vuota)
' risponde False: si continua con l'elenco che c'e'.
Public Function ElencoGareCambiato() As Boolean
    Dim firma As String
    firma = FirmaElencoGare()
    ElencoGareCambiato = (Len(firma) > 0 And firma <> mFirmaElencoGare)
End Function

' Rifa' l'elenco delle gare solo se serve. Un errore non ferma la stampa.
Private Sub AggiornaElencoGare()
    On Error GoTo errore
    If ElencoGareCambiato() Then Call RiempiElencoGare
    Exit Sub
errore:
    RegistraEvento "Nuoto.AggiornaElencoGare", "Elenco gare online non aggiornato: " & Err.Description
End Sub

Sub CreaIndiceGare()
    Dim risposta As Integer
    DoCmd.SetWarnings False
    Dim nomeFileFineCorpo As String
    Dim percorsoWeb As String
    Dim NomeFileLoc As String
    Dim nomeFileIndiceTurni As String
    Dim flagUpload As Integer
    Dim percorsoClSocieta As String
    Dim nomeFileTestaClsSocieta As String
    Dim nomeFileClassificaSocietaWeb As String

    NomeFileLoc = NomefileLocalita
    percorsoWeb = PercorsoDatabase & "appoggiofile\web\" & NomeFileLoc & "\"
    If Dir(percorsoWeb, vbDirectory) = "" Then
        MkDir (percorsoWeb)
    Else
        Call DeleteFileweb
    End If

    Call RiempiElencoGare           ' elenco delle gare online (tabella IndiceGare)

    nomeFileIndiceTurni = percorsoWeb & NomeFileLoc & ".htm"
    If Dir(nomeFileIndiceTurni) = "" Then
        flagUpload = 1
    End If
    ' 26/12/2026: classifiche combinate a punti con "Pubblicata" = Si'. Prima
    ' dell'indice, che collega solo le pagine appena scritte.
    Call ClCombPubblicaOnline(percorsoWeb, NomeFileLoc)
    Call IndiceTurniHtml(nomeFileIndiceTurni, percorsoWeb)
    'If flagUpload = 1 Then
    nomeFileFineCorpo = "1000_fine_corpo.txt"
    nomeFileTestaClsSocieta = "00_testaclsocieta.txt"
    percorsoClSocieta = percorsoWeb & "clsocieta\"
    If Forms!LocalitàDati!CLSocietaWeb Then
        If Dir(percorsoClSocieta, vbDirectory) = "" Then
            MkDir (percorsoClSocieta)
        Else
            Call DeleteFileweb
        End If
        Call TestataClSocietaHtml(percorsoClSocieta, nomeFileTestaClsSocieta, nomeFileFineCorpo)
        nomeFileClassificaSocietaWeb = "01_" & NomeFileLoc & "_classificasocieta.txt"
        Call ClassificaSocietaWeb(nomeFileClassificaSocietaWeb, NomeFileLoc, percorsoWeb)
    End If
    Call UploadFTP(percorsoWeb, NomeFileLoc & ".htm", 1)
    'End If

    ' rev. 19/12/2026: nuova pubblicazione (v2): pagina index.htm e indice
    ' meeting.js nella cartella /dbmaster/<cartella gara>/ (modPubblicazioneWeb)
    If PubblicazioneV2Attiva() Then Call PreparaPubblicazioneV2

    ' rev. 27/12/2026: programma gare all'app Take Time (modTakeTime). Parte solo
    ' se l'invio e' acceso per la manifestazione; per escluderlo commentare la riga.
    If TakeTimeAttivo() Then Call TakeTimeInviaProgramma(True)
End Sub
Sub trasferisciRisultatiWeb(Optional Passaggi As Integer = 0)
    Dim Percorso As String
    Dim risposta As Integer

    Percorso = PercorsoDatabase & "AppoggioFile\web\" & NomefileLocalita & "\"
    ' rev. 27/12/2026: se e' cambiato un iscritto, una squadra o una gara l'elenco
    ' va rifatto prima di leggere i risultati, che si uniscono a IndiceGare.
    Call AggiornaElencoGare
    ' rev. 27/12/2026: con la nuova pubblicazione (v2) accesa le pagine dei turni
    ' nel vecchio formato non si creano ne' si caricano piu', per FIN e UISP
    ' (modPubblicazioneWeb.SoloPubblicazioneV2). Con la v2 spenta: come sempre.
    If Not SoloPubblicazioneV2() Then risposta = risultatiWeb(Percorso, Passaggi)

    ' rev. 19/12/2026: nuova pubblicazione risultati (v2, file dati + pagina
    ' fissa). Solo se accesa per la manifestazione aperta; i suoi errori non
    ' fermano nulla (modPubblicazioneWeb).
    If PubblicazioneV2Attiva() Then Call PubblicaGareV2(Passaggi)

    ' rev. 27/12/2026: risultati delle gare appena stampate all'app Take Time
    ' (modTakeTime). Solo se l'invio e' acceso; i suoi errori non fermano nulla.
    If TakeTimeAttivo() Then Call TakeTimeInviaGareStampate
End Sub
Sub IndiceGareHtml(ByVal percorsoTurno As String, ByVal nomeFileIndice As String, ByVal nomeFileFineCorpo As String, ByVal TurnoImp As Integer, ByVal percorsoWeb As String)
On Error GoTo Err_IndiceGareHtml
    Dim qdfRisultati As Object
    Dim rcsRisultati As Object
    Dim Percorso As String
    Dim turnoTemp As String
    Dim numFile As Integer
    Dim Testata As String
    Dim NomeFileLoc As String
    Dim linkGara As String

    NomeFileLoc = NomefileLocalita
    Testata = "<!DOCTYPE html><html><head><meta charset=""ISO-8859-1""><title>Risultati Nuoto " & NomeFileLoc & "_t" & Format(TurnoImp, "00") & "</title>" & vbCrLf & _
      "<meta name=""viewport"" content=""width=device-width, initial-scale=1"">" & _
      "<link rel=""stylesheet"" href=""asset_risultati_web/css/style.css"">" & vbCrLf & _
      "<script type='text/javascript'>window.onload = function () {setTimeout('location.reload(false)', 120000);}</script>" & vbCrLf & _
      "</head><body><div class='container'><a id=""inizio""></a>" & vbCrLf & _
      "<a class='ritorno-turni' href=./" & NomeFileLoc & ".htm>MENU TURNI</a>"
    Const fineTestata = "</div><pre>"
    Const fineCorpo = "</pre>" & vbCrLf & _
      "<a href='#inizio' title='Go to top' id='myBtn'>Inizio</a>" & vbCrLf & _
      "<script type='text/javascript'>window.onscroll=function(){scrollFunction()};function scrollFunction(){if(document.body.scrollTop>120||document.documentElement.scrollTop>120){document.getElementById('myBtn').style.display ='block';}else{document.getElementById('myBtn').style.display='none';}}</script></div></body></html>"
    numFile = FreeFile
    Open percorsoTurno & nomeFileIndice For Output As #numFile
    Set qdfRisultati = CurrentDb.QueryDefs("QryIndiceGare")
    qdfRisultati.Parameters("[turnoimp]") = TurnoImp
    Set rcsRisultati = qdfRisultati.OpenRecordset
    If Not rcsRisultati.EOF Then
        Print #numFile, Testata
        turnoTemp = rcsRisultati!DescTurnoHtml
        Print #numFile, turnoTemp
    End If
    Do Until rcsRisultati.EOF
        Print #numFile, "<div class='collegamenti'>"
        Do Until rcsRisultati.EOF
            linkGara = rcsRisultati!DescGaraHtml
            rcsRisultati.MoveNext
            If Not rcsRisultati.EOF Then
                Print #numFile, linkGara & " / "
            Else
                Print #numFile, linkGara
            End If
        Loop
    Loop
    Print #numFile, fineTestata
    Close #numFile
    Open percorsoTurno & nomeFileFineCorpo For Output As #numFile
    Print #numFile, fineCorpo
    Close #numFile
Exit_IndiceGareHtml:
    On Error Resume Next
    Close #numFile
    Set qdfRisultati = Nothing
    Set rcsRisultati = Nothing
    Exit Sub
Err_IndiceGareHtml:
    GestisciErrore "IndiceGareHtml"   ' revisione: messaggio + registro + ripristino avvisi (era: MsgBox Err.Description)
    Resume Exit_IndiceGareHtml
End Sub
Sub IndiceGareHtml_old(Optional ByVal NomeFile As String = "")
    Dim rcsRisultati As Object
    Set rcsRisultati = CreateObject("ADODB.Recordset")   ' late binding (era: As New ADODB.Recordset)
    Dim Percorso As String
    Dim turnoTemp As String

    Const Testata = "<!DOCTYPE html><html><head><meta charset=""ISO-8859-1""><title>Risultati Nuoto</title>" & vbCrLf & _
      "<meta name=""viewport"" content=""width=device-width, initial-scale=1"">" & _
      "<style type='text/css'>" & vbCrLf & _
      "body {font-family:arial;}" & vbCrLf & _
      ".menu {font-size:1.1em;}" & vbCrLf & _
      ".grassetto {font-weight:bold}" & vbCrLf & _
      "a:link{color:#0040ff;} a:visited{color:#0040ff;} a:hover{color:#ff00ff;}" & vbCrLf & _
      ".collegamenti {font-size:0.75em;}" & vbCrLf & _
      "p {margin-left: 0.3em;}" & vbCrLf & _
      "pre {overflow:auto;}" & vbCrLf & _
      "</style></head><body><div class=""menu""><a id=""inizio""></a>"
    Const fineTestata = "</p></div><pre>"
    If NomeFile = "" Then
        NomeFile = NomefileLocalita()
        Percorso = PercorsoDatabase & "AppoggioFile\web\"
        If Dir(Percorso, vbDirectory) = "" Then
            MkDir (Percorso)
        End If
        NomeFile = Percorso & "00_" & Format(NomeFile, "<") & "_indice.txt"
        'NomeFile = percorso & Format(NomeFile, "<") & "_indice.htm"
    End If
    Open NomeFile For Output As #1
    rcsRisultati.Open "QryIndiceGare", CurrentProject.Connection, adOpenForwardOnly
    If Not rcsRisultati.EOF Then
        Print #1, Testata
        turnoTemp = rcsRisultati!DescTurnoHtml
        Print #1, turnoTemp
    End If
    Do Until rcsRisultati.EOF
        Do While rcsRisultati!DescTurnoHtml = turnoTemp
            Print #1, rcsRisultati!DescGaraHtml & " / "
            rcsRisultati.MoveNext
            If rcsRisultati.EOF Then
                Exit Do
            End If
        Loop
        If rcsRisultati.EOF Then
            Exit Do
        End If
        turnoTemp = rcsRisultati!DescTurnoHtml
        Print #1, "</p>" & vbCrLf & turnoTemp
    Loop
    Print #1, fineTestata
Exit_IndiceGareHtml:
    On Error Resume Next
    Close #1
    Exit Sub
Err_IndiceGareHtml:
    GestisciErrore "IndiceGareHtml_old"   ' revisione: messaggio + registro + ripristino avvisi (era: MsgBox Err.Description)
    Resume Exit_IndiceGareHtml
End Sub
Function risultatiWeb(Percorso As String, Optional ByVal StampaPassaggi As Integer = 0)
    Dim cmdRisultati As Object
    Set cmdRisultati = CreateObject("ADODB.Command")   ' late binding (era: As New ADODB.Command)
    Dim rcsRisultati As Object
    Set rcsRisultati = CreateObject("ADODB.Recordset")   ' late binding (era: As New ADODB.Recordset)
    Dim cmdClSocietà As Object
    Dim rcsClsocietà As Object
    Dim rcsGare As Object
    Set rcsGare = CreateObject("ADODB.Recordset")   ' late binding (era: As New ADODB.Recordset)
    Dim RecordGara
    Dim lunghezza As Integer
    Dim Differenza As Integer
    Dim GaraTemp As String
    Dim CategoriaTemp As String
    Dim SessoTemp As String
    Dim StringaGara As String
    Dim CategoriaTempClSocietà As String
    Dim DescLocalità As String
    Dim DescLocalità1 As String
    Dim DescLocalità2 As String
    Dim DescLocalità3 As String
    Dim Riga1DescLocalità As Integer
    Dim Riga2DescLocalità As Integer
    Dim CmdDettaglio As Object
    Set CmdDettaglio = CreateObject("ADODB.Command")   ' late binding (era: As New ADODB.Command)
    Dim rcsDettaglio As Object
    Dim StampaPassaggiTxt As Boolean
    Dim cmdPassaggio As Object
    Set cmdPassaggio = CreateObject("ADODB.Command")   ' late binding (era: As New ADODB.Command)
    Dim RcsPassaggio As Object
    Set RcsPassaggio = CreateObject("ADODB.Recordset")   ' late binding (era: As New ADODB.Recordset)
    Dim turnoTemp As Integer
    Dim qdfDettaglio As Object
    Dim a As String
    Dim i As Integer
    Dim Link As String
    Dim nomeFileIndice As String
    Const fineTestata = "</pre></body></html>"
    Dim DescStaffettone1parte As String
    Dim DescStaffettone2parte As String
    Dim posStr As Integer
    Dim Piazzamento As String
    Dim PiazzamentoVuoto As Integer
    Dim descTipoClassifica As String
    Dim NomeFileGara As String
    Dim NomeFileGaraTemp As String
    Dim nomeFileGareTurnoHtml As String
    Dim stampaTestaTurno As Integer

    stampaTestaTurno = 1
    NomeFileGaraTemp = ""
    risultatiWeb = 0
    DescLocalità = DLookup("Descrizione", "Località", "IdLocalità = " & Forms!ImpostaLocalitàMeeting!CercaLocalità)
    Riga1DescLocalità = InStr(1, DescLocalità, Chr(13))
    If Riga1DescLocalità <> 0 Then
        DescLocalità1 = Left(DescLocalità, Riga1DescLocalità - 1)
        Riga2DescLocalità = InStr(Riga1DescLocalità + 1, DescLocalità, Chr(13))
        If Riga2DescLocalità <> 0 Then
            DescLocalità2 = mID(DescLocalità, Riga1DescLocalità + 2, (Riga2DescLocalità - (Riga1DescLocalità + 2)))
            DescLocalità3 = mID(DescLocalità, Riga2DescLocalità + 2)
        Else
            DescLocalità2 = mID(DescLocalità, Riga1DescLocalità + 2)
            DescLocalità3 = ""
        End If
    Else
        DescLocalità1 = DescLocalità
        DescLocalità2 = ""
        DescLocalità3 = ""
    End If
    Close #1
    cmdRisultati.CommandText = "QryEsportaRisultatiWeb"
    cmdRisultati.ActiveConnection = CurrentProject.Connection
    cmdRisultati.CommandType = adCmdTable
    cmdRisultati.Parameters(0) = Forms!inizio!Comitato
    cmdRisultati.Parameters(1) = Forms!ImpostaLocalitàMeeting!CercaLocalità
    rcsRisultati.Open cmdRisultati
    Do Until rcsRisultati.EOF
        If NomeFileGaraTemp <> Percorso & "t" & Format(rcsRisultati!Turno, "00") & "\" & rcsRisultati!NomeFileWeb Then
            Close #1
            If turnoTemp > 0 And turnoTemp <> rcsRisultati!Turno Then
                nomeFileGareTurnoHtml = NomefileLocalita & "_t" & Format(turnoTemp, "00") & ".htm"
                Call UnisciFileweb(nomeFileGareTurnoHtml, Percorso & "t" & Format(turnoTemp, "00") & "\", Percorso)
                Call UploadFTP(Percorso, nomeFileGareTurnoHtml)
            End If
            NomeFileGara = Percorso & "t" & Format(rcsRisultati!Turno, "00") & "\" & rcsRisultati!NomeFileWeb
            Open NomeFileGara For Output As #1
            NomeFileGaraTemp = NomeFileGara
        End If
        'If turnoTemp <> rcsRisultati!Turno Then
        'If rcsRisultati!GaraNum = 1 Then
        If stampaTestaTurno = 1 Then
            DescLocalità3 = rcsRisultati!DescTurno
            Print #1, ""
            Print #1, "-------------------------------------------------------------------------------"
            Print #1, String((80 - Len(DescLocalità1)) / 2, " ") & DescLocalità1
            Print #1, String((80 - Len(DescLocalità2)) / 2, " ") & DescLocalità2
            Print #1, String((80 - Len(DescLocalità3)) / 2, " ") & DescLocalità3
        End If
        stampaTestaTurno = 0
        If rcsRisultati!Staffetta = False Then
            If StampaPassaggi Then
                If DCount("CodiceAtleta", "QryStampaPassaggi", "IdgaraLocalità = " & rcsRisultati!IdGaraLocalità) > 0 Then
                    StampaPassaggiTxt = True
                Else
                    StampaPassaggiTxt = False
                End If
            Else
                StampaPassaggiTxt = False
            End If
        Else
            StampaPassaggiTxt = True
        End If
        turnoTemp = rcsRisultati!Turno
        GaraTemp = rcsRisultati!Descgara
        Link = rcsRisultati!IdLinkHtml
        Print #1, "-------------------------------------------------------------------------------"
        Print #1, Link & "  ---   " & rcsRisultati!Descgara & "   --- "
        Print #1, "-------------------------------------------------------------------------------"
        Do While GaraTemp = rcsRisultati!Descgara And turnoTemp = rcsRisultati!Turno
            CategoriaTemp = rcsRisultati!Categoria
            Do While CategoriaTemp = rcsRisultati!Categoria And GaraTemp = rcsRisultati!Descgara
                If rcsRisultati!Staffetta = False Then
                    Piazzamento = rcsRisultati!PiazzamentoTxt
                    lunghezza = Len(Piazzamento)
                    Differenza = 3 - lunghezza
                    RecordGara = RecordGara & " " & Piazzamento & String(Differenza, " ") & " "
                    lunghezza = Len(Left(rcsRisultati!AtletaTxt, 22))
                    Differenza = 22 - lunghezza
                    RecordGara = RecordGara & Left(rcsRisultati!AtletaTxt, 22) & String(Differenza, " ") & " "
                    RecordGara = RecordGara & Replace(rcsRisultati!DescCategoria, " ", "") & " " 'Right(RcsRisultati!AnnoNascita, 2) & " "
                    RecordGara = RecordGara & rcsRisultati!AnnoNascita & "  "
                    'RecordGara = RecordGara & rcsRisultati!SessoTxt & "  "
                    lunghezza = Len(Left(rcsRisultati!Società, 25))
                    Differenza = 25 - lunghezza
                    RecordGara = RecordGara & Left(rcsRisultati!Società, 25) & String(Differenza, " ") & " "
                    lunghezza = Len(Left(rcsRisultati!TempoGaraTxt, 8))
                    Differenza = 8 - lunghezza
                    RecordGara = RecordGara & rcsRisultati!TempoGaraTxt & String(Differenza, " ") & " "
                    If rcsRisultati!PunteggioTxt <> "" Then
                        lunghezza = Len(rcsRisultati!PunteggioTxt)
                        If lunghezza > 5 Then
                            Differenza = 9 - lunghezza
                            RecordGara = RecordGara & String(Differenza, " ") & rcsRisultati!PunteggioTxt & "     "
                        Else
                            Differenza = 5 - lunghezza
                            RecordGara = RecordGara & String(Differenza, " ") & rcsRisultati!PunteggioTxt & "(" & rcsRisultati!PuntiTab & ") "
                        End If

                    Else
                        RecordGara = RecordGara & "            " 'String(Differenza, " ") & RcsRisultati!Punteggio & " "
                    End If

                    If rcsRisultati!DescPrimatoTxt <> "" Then
                        RecordGara = RecordGara & " R." & Replace(rcsRisultati!DescPrimatoTxt, " ", "")
                    End If
                Else
                    Piazzamento = rcsRisultati!PiazzamentoTxt
                    'Piazzamento = rcsRisultati!PiazzamentoTxt
                    lunghezza = Len(Piazzamento)
                    Differenza = 3 - lunghezza
                    RecordGara = RecordGara & " " & Piazzamento & String(Differenza, " ") & " "
                    lunghezza = Len(Left(rcsRisultati!Società, 49))
                    Differenza = 49 - lunghezza
                    RecordGara = RecordGara & Left(rcsRisultati!Società, 49) & String(Differenza, " ") & " "
                    lunghezza = Len(Left(rcsRisultati!TempoGaraTxt, 8))
                    Differenza = 8 - lunghezza
                    RecordGara = RecordGara & rcsRisultati!TempoGaraTxt & String(Differenza, " ") & " "
                    'Lunghezza = Len(Left(rcsRisultati!Atleta1, 23))
                    'Differenza = 23 - Lunghezza
                    'RecordGara = RecordGara & rcsRisultati!Atleta1 & String(Differenza, " ") & " "
                    'RecordGara = RecordGara & rcsRisultati!TempoFrazione1 & " "
                    If rcsRisultati!PunteggioTxt <> "" Then
                        lunghezza = Len(rcsRisultati!PunteggioTxt)
                        If lunghezza > 5 Then
                            Differenza = 9 - lunghezza
                            RecordGara = RecordGara & String(Differenza, " ") & rcsRisultati!PunteggioTxt & "     "
                        Else
                            Differenza = 5 - lunghezza
                            RecordGara = RecordGara & String(Differenza, " ") & rcsRisultati!PunteggioTxt & "(" & rcsRisultati!PuntiTab & ") "
                        End If
                    Else
                        lunghezza = 0
                        Differenza = 12 - lunghezza
                        RecordGara = RecordGara & String(Differenza, " ") & " "
                    End If
                    If rcsRisultati!DescPrimatoTxt <> "" Then
                        RecordGara = RecordGara & " R." & Replace(rcsRisultati!DescPrimatoTxt, " ", "")
                    End If
                End If
                Print #1, RecordGara
                RecordGara = Null
                If StampaPassaggiTxt Then
                    If rcsRisultati!Staffetta = False Then
                        ' Late binding: il comando viene ricreato per ogni atleta, perché a fine giro
                        ' viene azzerato con Set cmdPassaggio = Nothing (prima lo ricreava 'As New' in automatico)
                        Set cmdPassaggio = CreateObject("ADODB.Command")
                        cmdPassaggio.CommandText = "qryPassaggio"
                        cmdPassaggio.ActiveConnection = CurrentProject.Connection
                        cmdPassaggio.CommandType = adCmdTable
                        cmdPassaggio.Parameters("[CodiceAtletaImp]") = rcsRisultati!CodiceAtleta
                        cmdPassaggio.Parameters("[IdGaraLocalitàImp]") = rcsRisultati!IdGaraLocalità
                        'cmdPassaggio.Parameters("[RegistrazioneImp]") = rcsRisultati!Registrazione
                        RcsPassaggio.Open cmdPassaggio

                        If Not RcsPassaggio.EOF Then
                            i = 0
                            Do Until RcsPassaggio.EOF
                                i = i + 1
                                RecordGara = RecordGara & RcsPassaggio!Passaggio
                                If i = 4 Then
                                    Print #1, RecordGara
                                    RecordGara = Null
                                    i = 0
                                End If
                                RcsPassaggio.MoveNext
                            Loop
                            If i > 0 Then
                                Print #1, RecordGara
                            End If
                            RecordGara = Null
                            Print #1, ""
                        End If
                        RcsPassaggio.Close
                        Set cmdPassaggio = Nothing
                        RecordGara = Null
                    Else
                        If rcsRisultati!DescRido <> "" Then
                            'posStr = IndexOfNth(rcsRisultati!DescStaffettone, 2, "-")
                            posStr = InStr(1, rcsRisultati!DescRido, "-")
                            'If posStr > 0 Then
                                'RecordGara = Left(rcsRisultati!DescStaffettone, posStr)
                                'Print #1, RecordGara
                                'RecordGara = "      " & Mid$(rcsRisultati!DescRido, posStr + 1)
                                'RecordGara = "      " & rcsRisultati!DescRido
                                RecordGara = rcsRisultati!DescRido
                                Print #1, RecordGara
                                Print #1, ""
                                RecordGara = Null
                            'End If
                        End If
                    End If
                End If
                rcsRisultati.MoveNext
                If rcsRisultati.EOF Then
                    Exit Do
                End If
            Loop
            Print #1, ""
             If rcsRisultati.EOF Then
                Exit Do
            End If
        Loop
        If rcsRisultati.EOF Then
            Close #1
            nomeFileGareTurnoHtml = NomefileLocalita & "_t" & Format(turnoTemp, "00") & ".htm"
            Call UnisciFileweb(nomeFileGareTurnoHtml, Percorso & "t" & Format(turnoTemp, "00") & "\", Percorso)
            Call UploadFTP(Percorso, nomeFileGareTurnoHtml)
            Exit Do
        End If
        If turnoTemp <> rcsRisultati!Turno Then
            stampaTestaTurno = 1
        Else
            stampaTestaTurno = 0
        End If
    Loop

'punto di inserimento per altre stampe
    risultatiWeb = 1

Exit_RisultatiWeb:
    On Error Resume Next
    Close #1
    Set CmdDettaglio = Nothing
    Set qdfDettaglio = Nothing
    Set rcsDettaglio = Nothing
    Set cmdRisultati = Nothing
    Set rcsRisultati = Nothing
    Set cmdClSocietà = Nothing
    Set rcsClsocietà = Nothing
    Set rcsGare = Nothing
    Exit Function
Err_RisultatiWeb:
    risultatiWeb = 0
    Resume Exit_RisultatiWeb
End Function
Function RisultatiwebTxt(Optional ByVal NomeFile As String = "")
On Error GoTo Err_Risultatitxt

    Dim db As Object
    Dim QdefRisultati As Object
    Dim rcsRisultati As Object
    Dim QdefGare As Object
    Dim QdfClSocietà As Object
    Dim rcsClsocietà As Object
    Dim qdefElencoQuery As Object
    Dim sqlString As String
    Dim RcsEleQueryStat As Object
    Dim RcsStatistica As Object
    Dim rcsGare As Object
    Dim RecordGara
    Dim Percorso As String
    Dim lunghezza As Integer
    Dim Differenza As Integer
    Dim GaraTemp As String
    Dim CategoriaTemp As String
    Dim DescLocalità As String
    Dim StringaGara As String
    Dim Testagara As String
    Dim TestaStaffetta As String
    Dim TestaAust As String

    Dim Riga1DescLocalità As String
    Dim Riga2DescLocalità As String
    Dim DescLocalità1 As String
    Dim DescLocalità2 As String
    Dim DescLocalità3 As String
    Dim tempfascia As Integer
    Dim valore
    Dim StampaPassaggiTxt As Boolean
    Dim cmdPassaggio As Object
    Set cmdPassaggio = CreateObject("ADODB.Command")   ' late binding (era: As New ADODB.Command)
    Dim RcsPassaggio As Object
    Set RcsPassaggio = CreateObject("ADODB.Recordset")   ' late binding (era: As New ADODB.Recordset)
    Dim colonnaPunti2 As String
    Dim ColonnaCodiceAtleta As String
    Dim i As Integer

    DescLocalità = DLookup("Descrizione", "Località", "IdLocalità = " & Forms!ImpostaLocalitàMeeting!CercaLocalità)
    Riga1DescLocalità = InStr(1, DescLocalità, Chr(13))
    If Riga1DescLocalità <> 0 Then
        DescLocalità1 = Left(DescLocalità, Riga1DescLocalità - 1)
        Riga2DescLocalità = InStr(Riga1DescLocalità + 1, DescLocalità, Chr(13))
        If Riga2DescLocalità <> 0 Then
            DescLocalità2 = mID(DescLocalità, Riga1DescLocalità + 2, (Riga2DescLocalità - (Riga1DescLocalità + 2)))
            DescLocalità3 = mID(DescLocalità, Riga2DescLocalità + 2)
        Else
            DescLocalità2 = mID(DescLocalità, Riga1DescLocalità + 2)
            DescLocalità3 = ""
        End If
    Else
        DescLocalità1 = DescLocalità
        DescLocalità2 = ""
        DescLocalità3 = ""
    End If
    Close #1
    Percorso = PercorsoDatabase
    If NomeFile = "" Then
        Percorso = PercorsoDatabase & "AppoggioFile\"
        NomeFile = Format(Forms!ImpostaLocalitàMeeting!CercaLocalità.Column(1), ">")
        NomeFile = Replace(NomeFile, ".", "")
        NomeFile = Replace(NomeFile, " ", "")
        NomeFile = Replace(NomeFile, "'", "")
        NomeFile = Replace(NomeFile, """", "")
        NomeFile = Replace(NomeFile, "/", "-")
        NomeFile = Replace(NomeFile, "\", "-")
        NomeFile = NomeFile & ".txt"
        NomeFile = Percorso & NomeFile
    End If
    Open NomeFile For Output As #1
    Print #1, ""
    Print #1, DescLocalità1
    Print #1, DescLocalità2
    TestaStaffetta = "    Societa                   Reg Categ   TempoTot  Primo frazionista      Tempo     Punti"
    If Forms!LocalitàDati!TipoCampionato > 2 Then
        Testagara = "   Atleta                    Cat       Societa                   Reg Tempo      Punti"
        TestaStaffetta = "    Societa                  Reg Categ    TempoTot     Punti"
    Else
        Testagara = "   Atleta                     Cat       Societa                   Tempo          Punti"
        TestaStaffetta = "    Societa                  Categ    TempoTot    Punti"
    End If
        TestaAust = "   Atleta                    Anno Societa                   Reg"

    Set QdefRisultati = db.QueryDefs("QryEsportaRisultatiTxt")
    QdefRisultati.Parameters("Forms!ImpostaLocalitàMeeting!CercaLocalità") = Forms!ImpostaLocalitàMeeting!CercaLocalità

    Set rcsRisultati = QdefRisultati.OpenRecordset()
    Do Until rcsRisultati.EOF
        GaraTemp = rcsRisultati!Descgara
        Print #1, ""
        Print #1, "----------------------------------------------------------------------------------------"
        Print #1, "   ---   " & rcsRisultati!Descgara & "   ---"
        If rcsRisultati!Staffetta = True Then
            Print #1, TestaStaffetta
        ElseIf rcsRisultati!Gara Like "aus*" Then
            Print #1, TestaAust
        Else
            Print #1, Testagara
        End If
        Print #1, "----------------------------------------------------------------------------------------"
        If Forms!StampaRiepilogoRisultati!StampaPassaggi And DCount("CodiceAtleta", "QryStampaPassaggi", "IdGaraLocalità = " & rcsRisultati!IdGaraLocalità) > 0 Then
            StampaPassaggiTxt = True
        Else
            StampaPassaggiTxt = False
        End If
        Do While GaraTemp = rcsRisultati!Descgara
            If rcsRisultati!Gara Like "aus*" And Not rcsRisultati!Staffetta Then
                lunghezza = Len(rcsRisultati!Piazzamento)
                Differenza = 2 - lunghezza
                RecordGara = RecordGara & rcsRisultati!Piazzamento & String(Differenza, " ") & " "
                lunghezza = Len(rcsRisultati!AtletaTxt)
                Differenza = 25 - lunghezza
                If Differenza < 0 Then
                    Differenza = 0
                End If
                RecordGara = RecordGara & rcsRisultati!AtletaTxt & String(Differenza, " ") & " "
                RecordGara = RecordGara & rcsRisultati!AnnoNascita & " "
                'RecordGara = RecordGara & RcsRisultati!SessoTxt & "  "
                lunghezza = Len(rcsRisultati!NomeSocietà)
                Differenza = 25 - lunghezza
                If Differenza < 0 Then
                    Differenza = 0
                End If
                RecordGara = RecordGara & rcsRisultati!NomeSocietà & String(Differenza, " ") & " "
                If Forms!LocalitàDati!TipoCampionato > 2 Then
                    If rcsRisultati!Straniera Then
                        RecordGara = RecordGara & rcsRisultati!Nazione & " "
                    Else
                        RecordGara = RecordGara & rcsRisultati!Regione & " "
                    End If
                End If
                RecordGara = RecordGara & "         " '& RcsRisultati!TempoGaraTxt & " "
                If Not IsNull(rcsRisultati!GaraAustraliana) Then
                    lunghezza = Len(rcsRisultati!GaraAustraliana)
                    Differenza = 7 - lunghezza
                    RecordGara = RecordGara & rcsRisultati!GaraAustraliana & String(Differenza, " ") & " "
                End If
                Print #1, RecordGara
                RecordGara = Null
                If StampaPassaggiTxt Then
                    ' Late binding: il comando viene ricreato per ogni atleta, perché a fine giro
                    ' viene azzerato con Set cmdPassaggio = Nothing (prima lo ricreava 'As New' in automatico)
                    Set cmdPassaggio = CreateObject("ADODB.Command")
                    cmdPassaggio.CommandText = "qryPassaggio"
                    cmdPassaggio.ActiveConnection = CurrentProject.Connection
                    cmdPassaggio.CommandType = adCmdTable
                    cmdPassaggio.Parameters("[CodiceAtletaImp]") = rcsRisultati!CodiceAtleta
                    cmdPassaggio.Parameters("[IdGaraLocalitàImp]") = rcsRisultati!IdGaraLocalità
                    RcsPassaggio.Open cmdPassaggio
                    If Not RcsPassaggio.EOF Then
                        RecordGara = RecordGara & String(3, " ")
                        Do Until RcsPassaggio.EOF
                            RecordGara = RecordGara & RcsPassaggio!Passaggio
                            RcsPassaggio.MoveNext
                        Loop
                        Print #1, RecordGara
                        RecordGara = Null
                        Print #1, ""
                    End If
                    RcsPassaggio.Close
                    Set cmdPassaggio = Nothing
                    RecordGara = Null
                End If
                rcsRisultati.MoveNext
                If rcsRisultati.EOF Then
                    Exit Do
                End If
            Else
                CategoriaTemp = rcsRisultati!Categoria
                Do While CategoriaTemp = rcsRisultati!Categoria And GaraTemp = rcsRisultati!Descgara
                    If rcsRisultati!Staffetta = False Then
                        Select Case Forms!LocalitàDati!TipoPunteggio2
                            Case 1
                                colonnaPunti2 = rcsRisultati!PuntiTabTxt
                            Case 2
                                colonnaPunti2 = rcsRisultati!Punteggio
                            Case Else
                                colonnaPunti2 = ""
                        End Select

                        lunghezza = Len(rcsRisultati!PiazzamentoTxt)
                        Differenza = 3 - lunghezza
                        If Differenza < 0 Then Differenza = 0
                        RecordGara = RecordGara & rcsRisultati!PiazzamentoTxt & String(Differenza, " ") & " "
                        lunghezza = Len(rcsRisultati!AtletaTxt)
                        Differenza = 25 - lunghezza
                        If Differenza < 0 Then
                            Differenza = 0
                        End If
                        RecordGara = RecordGara & rcsRisultati!AtletaTxt & String(Differenza, " ") & " "
                        RecordGara = RecordGara & rcsRisultati!DescCategoria & " "
                        RecordGara = RecordGara & rcsRisultati!AnnoNascita & "  "
                        'RecordGara = RecordGara & RcsRisultati!SessoTxt & "  "
                        lunghezza = Len(rcsRisultati!NomeSocietà)
                        Differenza = 25 - lunghezza
                        If Differenza < 0 Then
                            Differenza = 0
                        End If
                        RecordGara = RecordGara & rcsRisultati!NomeSocietà & String(Differenza, " ") & " "
                        If Forms!LocalitàDati!TipoCampionato > 2 Then
                            If rcsRisultati!Straniera Then
                                RecordGara = RecordGara & rcsRisultati!Nazione & " "
                            Else
                                RecordGara = RecordGara & rcsRisultati!Regione & " "
                            End If
                        End If
                        lunghezza = Len(Left(rcsRisultati!TempoGaraTxt, 10))
                        Differenza = 10 - lunghezza
                        If Differenza < 0 Then
                            Differenza = 0
                        End If
                        RecordGara = RecordGara & TestoColonnaTempo(rcsRisultati!TempoGaraTxt, 10) & String(Differenza, " ") & " "
                        If rcsRisultati!PunteggioTxt <> "" Then
                            lunghezza = Len(rcsRisultati!PunteggioTxt)
                            Differenza = 9 - lunghezza
                            RecordGara = RecordGara & String(Differenza, " ") & rcsRisultati!PunteggioTxt & " "
                        Else
                            Differenza = 9
                            RecordGara = RecordGara & String(Differenza, " ") & " "
                        End If
                        lunghezza = Len(colonnaPunti2)
                        If lunghezza > 0 Then
                            Differenza = 7 - lunghezza
                            RecordGara = RecordGara & String(Differenza, " ") & colonnaPunti2 & " "
                        End If
                        RecordGara = RecordGara & rcsRisultati!DescPrimatoTxt
                        Print #1, RecordGara
                        RecordGara = Null
                        If StampaPassaggiTxt Then
                            ' Late binding: il comando viene ricreato per ogni atleta, perché a fine giro
                            ' viene azzerato con Set cmdPassaggio = Nothing (prima lo ricreava 'As New' in automatico)
                            Set cmdPassaggio = CreateObject("ADODB.Command")
                            cmdPassaggio.CommandText = "qryPassaggio"
                            cmdPassaggio.ActiveConnection = CurrentProject.Connection
                            cmdPassaggio.CommandType = adCmdTable
                            cmdPassaggio.Parameters("[CodiceAtletaImp]") = rcsRisultati!CodiceAtleta
                            cmdPassaggio.Parameters("[IdGaraLocalitàImp]") = rcsRisultati!IdGaraLocalità
                            RcsPassaggio.Open cmdPassaggio
                            If Not RcsPassaggio.EOF Then
                                'Print #1, ""
                                i = 0
                                RecordGara = RecordGara & String(3, " ")
                                Do Until RcsPassaggio.EOF
                                    i = i + 1
                                    RecordGara = RecordGara & RcsPassaggio!Passaggio
                                    If i = 3 Then
                                        Print #1, RecordGara
                                        RecordGara = Null
                                        i = 0
                                        RecordGara = RecordGara & String(3, " ")
                                    End If
                                    RcsPassaggio.MoveNext
                                Loop
                                If i > 0 Then
                                    Print #1, RecordGara
                                End If
                                RecordGara = Null
                                'Print #1, ""
                            End If
                            RcsPassaggio.Close
                            Set cmdPassaggio = Nothing
                            'Print #1, RecordGara
                            'Print #1, ""
                            RecordGara = Null
                        End If
                    Else
                        lunghezza = Len(rcsRisultati!Piazzamento)
                        Differenza = 3 - lunghezza
                        RecordGara = RecordGara & rcsRisultati!Piazzamento & String(Differenza, " ") & " "
                        lunghezza = Len(rcsRisultati!NomeSocietà)
                        Differenza = 25 - lunghezza
                        If Differenza < 0 Then
                            RecordGara = RecordGara & Left(rcsRisultati!NomeSocietà, 25) & " "
                        Else
                            RecordGara = RecordGara & rcsRisultati!NomeSocietà & String(Differenza, " ") & " "
                        End If
                        If Forms!LocalitàDati!TipoCampionato > 2 Then
                            If rcsRisultati!Straniera Then
                                RecordGara = RecordGara & rcsRisultati!Nazione & " "
                            Else
                                RecordGara = RecordGara & rcsRisultati!Regione & " "
                            End If
                        End If
                        lunghezza = Len(rcsRisultati!DescCategoria)
                        Differenza = 8 - lunghezza
                        If Differenza < 0 Then
                            Differenza = 0
                        End If
                        RecordGara = RecordGara & rcsRisultati!DescCategoria & String(Differenza, " ") & " "


                        lunghezza = Len(Left(rcsRisultati!TempoGaraTxt, 10))
                        Differenza = 10 - lunghezza
                        If Differenza < 0 Then
                            Differenza = 0
                        End If
                        RecordGara = RecordGara & TestoColonnaTempo(rcsRisultati!TempoGaraTxt, 10) & String(Differenza, " ") & " "
                        If rcsRisultati!PunteggioTxt <> "" Then
                            lunghezza = Len(rcsRisultati!PunteggioTxt)
                            Differenza = 9 - lunghezza
                            RecordGara = RecordGara & String(Differenza, " ") & rcsRisultati!PunteggioTxt & " "
                        Else
                            Differenza = 9
                            RecordGara = RecordGara & String(Differenza, " ") & " "
                        End If

                        RecordGara = RecordGara & rcsRisultati!DescPrimatoTxt
                        Print #1, RecordGara
                        RecordGara = Null
                        lunghezza = Len(rcsRisultati!TempoFrazione1)
                        If lunghezza > 0 Then
                            RecordGara = RecordGara & String(3, " ")
                            'Lunghezza = Len(RcsRisultati!Atleta1)
                            'Differenza = 24 - Lunghezza
                            RecordGara = RecordGara & rcsRisultati!Atleta1 & "-" '& String(Differenza, " ") & " "
                            RecordGara = RecordGara & Trim(rcsRisultati!TempoFrazione1) & "-"
                            lunghezza = Len(rcsRisultati!TempoFrazione2)
                            If lunghezza > 0 Then
                                'RecordGara = RecordGara & String(3, " ")
                                'Lunghezza = Len(RcsRisultati!Atleta2)
                                'Differenza = 24 - Lunghezza
                                RecordGara = RecordGara & rcsRisultati!Atleta2 & "-" '& String(Differenza, " ") & " "
                                RecordGara = RecordGara & Trim(rcsRisultati!TempoFrazione2) & "-"
                                lunghezza = Len(rcsRisultati!TempoFrazione3)
                                If lunghezza > 0 Then
                                    'RecordGara = RecordGara & String(3, " ")
                                    'Lunghezza = Len(RcsRisultati!Atleta3)
                                    'Differenza = 24 - Lunghezza
                                    Print #1, RecordGara
                                    RecordGara = String(3, " ")
                                    RecordGara = RecordGara & rcsRisultati!Atleta3 & "-" '& String(Differenza, " ") & " "
                                    RecordGara = RecordGara & Trim(rcsRisultati!TempoFrazione3) & "-"
                                    lunghezza = Len(rcsRisultati!TempoFrazione4)
                                    If lunghezza > 0 Then
                                        'RecordGara = RecordGara & String(3, " ")
                                        'Lunghezza = Len(RcsRisultati!Atleta4)
                                        'Differenza = 24 - Lunghezza
                                        RecordGara = RecordGara & rcsRisultati!Atleta4 & "-" '& String(Differenza, " ") & " "
                                        RecordGara = RecordGara & Trim(rcsRisultati!TempoFrazione4) & "-"
                                    End If
                                End If
                            End If
                        End If
                        Print #1, RecordGara
                        RecordGara = Null
                    End If
                    rcsRisultati.MoveNext
                    If rcsRisultati.EOF Then
                        Exit Do
                    End If
                Loop
                Print #1, ""
                 If rcsRisultati.EOF Then
                    Exit Do
                End If
            End If
        Loop
        If rcsRisultati.EOF Then
            Exit Do
        End If
    Loop
    Set QdfClSocietà = db.QueryDefs("QryClassificaSocietàTxt")
    QdfClSocietà.Parameters("Forms!ImpostaLocalitàMeeting!CercaLocalità") = Forms!ImpostaLocalitàMeeting!CercaLocalità

    Set rcsClsocietà = QdfClSocietà.OpenRecordset
    If Not rcsClsocietà.EOF Then
        Print #1, ""
        Print #1, ""
        Print #1, "--------------------------------------------------------------------------------"
        Print #1, "   ---   CLASSIFICA SOCIETA'   ---"
        Print #1, "                                    Regione     Punt.   Oro  Arg Bro Nga  Med"
        Print #1, "--------------------------------------------------------------------------------"
        Do Until rcsClsocietà.EOF
            tempfascia = rcsClsocietà!IdFascia
            Print #1, ""
                If rcsClsocietà!IdFascia > 0 Then
                Print #1, "   ---   " & rcsClsocietà!DescFascia & "   ---"
                Print #1, ""
            End If
            Do While rcsClsocietà!IdFascia = tempfascia
                RecordGara = RecordGara & " "
                lunghezza = Len(rcsClsocietà!Piazzamento)
                Differenza = 3 - lunghezza
                RecordGara = RecordGara & rcsClsocietà!Piazzamento & String(Differenza, " ") & " "
                lunghezza = Len(rcsClsocietà!Società)
                Differenza = 30 - lunghezza
                If Differenza < 0 Then
                    RecordGara = RecordGara & Left(rcsClsocietà!Società, 30) & " "
                Else
                    RecordGara = RecordGara & rcsClsocietà!Società & String(Differenza, " ") & " "
                End If
                lunghezza = Len(rcsClsocietà!Reg)
                Differenza = 10 - lunghezza
                If Differenza < 0 Then
                    RecordGara = RecordGara & Left(rcsClsocietà!Reg, 10) & " "
                Else
                    RecordGara = RecordGara & rcsClsocietà!Reg & String(Differenza, " ") & " "
                End If
                Differenza = 9 - Len(Format(rcsClsocietà!Punteggio, "#.00"))
                RecordGara = RecordGara & String(Differenza, " ") & Format(rcsClsocietà!Punteggio, "#.00") & " "
                Differenza = 3 - Len(rcsClsocietà!Oro)
                RecordGara = RecordGara & String(Differenza, " ") & Format(rcsClsocietà!Oro) & " "
                Differenza = 3 - Len(rcsClsocietà!Argento)
                RecordGara = RecordGara & String(Differenza, " ") & Format(rcsClsocietà!Argento) & " "
                Differenza = 3 - Len(rcsClsocietà!Bronzo)
                RecordGara = RecordGara & String(Differenza, " ") & Format(rcsClsocietà!Bronzo) & " "
                Differenza = 3 - Len(rcsClsocietà!GareDisputate)
                RecordGara = RecordGara & String(Differenza, " ") & Format(rcsClsocietà!GareDisputate) & " "
                Differenza = 7 - Len(Format(rcsClsocietà!Media, "#.00"))
                RecordGara = RecordGara & String(Differenza, " ") & Format(rcsClsocietà!Media, "#.00")
                Print #1, RecordGara
                RecordGara = Null
                rcsClsocietà.MoveNext
                If rcsClsocietà.EOF Then
                    Exit Do
                End If
            Loop
        Loop
    End If
    DoCmd.SetWarnings False
    CurrentDb.Execute "delete * from StatisticaTxt"
    Call Statistica
    sqlString = "SELECT * FROM ElencoQueryStatisticaTxt ORDER BY Ordine"
    Set qdefElencoQuery = db.CreateQueryDef("", sqlString)
    Set RcsEleQueryStat = qdefElencoQuery.OpenRecordset()
    Do Until RcsEleQueryStat.EOF
        DoCmd.OpenQuery (RcsEleQueryStat!nomeQuery)
        RcsEleQueryStat.MoveNext
    Loop
    Set RcsStatistica = db.OpenRecordset("StatisticaTxt")
    Print #1, ""
    Print #1, ""
    Print #1, "----------------------------------------------------------------------------"
    Print #1, "   ---   STATISTICA FINALE     ---"
    Print #1, "----------------------------------------------------------------------------"
    Print #1, ""
    Do Until RcsStatistica.EOF
        RecordGara = RecordGara & " "
        lunghezza = Len(RcsStatistica!Descrizione)
        Differenza = 50 - lunghezza
        RecordGara = RecordGara & RcsStatistica!Descrizione & String(Differenza, " ")
        If IsNull(RcsStatistica!valore) Then
            valore = 0
        Else
            valore = RcsStatistica!valore
        End If
        If InStr(1, valore, ",") > 0 Then
            lunghezza = Len(valore) - 3
        Else
            lunghezza = Len(valore)
        End If
        Differenza = 5 - lunghezza
        RecordGara = RecordGara & String(Differenza, " ") & valore
        Print #1, RecordGara
        If RcsStatistica!finegruppo Then
            Print #1, ""
        End If
        RecordGara = Null
        RcsStatistica.MoveNext
    Loop
Exit_RisultatiTxt:
    On Error Resume Next
    Forms!inizio!Parametro1 = 0
    Close #1
    DoCmd.SetWarnings True
    Exit Function
Err_Risultatitxt:
    DoCmd.Echo True
    RegistraEvento "Nuoto.RisultatiwebTxt", "Errore " & Err.Number & ": " & Err.Description   ' rev. 18/12/2026
    MsgBox Err.Description
    Resume Exit_RisultatiTxt
End Function
Sub AggStaffetteRigaAtleti()
    DoCmd.SetWarnings False
    DoCmd.OpenQuery "cmdCreaStaffetteRigaAtleti"
    DoCmd.OpenQuery "cmdAggStaffetteRigaAtleti"
    DoCmd.DeleteObject acTable, "Temp_StaffettaRigaAtleti"
End Sub
Sub iscrivibili()
On Error GoTo err_iscrivibili
    Dim rcsIscrivibili As Object
    DoCmd.SetWarnings False
    CurrentDb.Execute "delete * from AtletiIscrivibili"
    CurrentDb.Execute "delete * from SocietaIscrivibili"
    If Forms!inizio!Comitato = "FIN" Then
        DoCmd.OpenQuery "cmdAccodaAtletiIscrivibiliDaIscritti"
        DoCmd.OpenQuery "cmdAccodaAtletiIscrivibiliDaAtletiSoloStaffetta"
        DoCmd.OpenQuery "cmdAccodaSocietaIscrivibili"
    Else
        DoCmd.OpenQuery "cmdAccodaAtletiIscrivibiliDaAtleti"
        DoCmd.OpenQuery "cmdAccodaSocietaIscrivibili"
    End If
    Set rcsIscrivibili = CurrentDb.OpenRecordset("Atletiiscrivibili")
    rcsIscrivibili.AddNew
    rcsIscrivibili!CodiceAtleta = "000000"
    rcsIscrivibili.Update
    rcsIscrivibili.Close
    Set rcsIscrivibili = Nothing
exit_iscrivibili:
    On Error Resume Next
    Set rcsIscrivibili = Nothing
    Exit Sub
err_iscrivibili:
    MsgBox "Sub Iscrivibili - " & Err.Description
    Resume exit_iscrivibili
End Sub
Function UnisciFileweb(Optional NomeFile As String = "", Optional Percorso As String = "", Optional PercorsoDest As String = "")
    Dim folderPath As String
    Dim DosCommand As String

    If Percorso = "" Then
        Percorso = PercorsoDatabase & "AppoggioFile\web\" & NomefileLocalita & "\"
    End If
    If PercorsoDest = "" Then
        PercorsoDest = Percorso
    End If
    If NomeFile = "" Then
        NomeFile = NomefileLocalita & ".htm"
    End If

    ' rev. 19/12/2026 (come DBMeeting): COPY /B (binario) non aggiunge in fondo
    ' il carattere 0x1A che compariva nelle pagine; i percorsi sono tra
    ' virgolette (spazi nei nomi); MyShell con Attendi = True aspetta che la
    ' copia sia finita, cosi' UploadFTP subito dopo carica la pagina completa
    ' (prima Shell partiva in parallelo e a volte si caricava la versione
    ' precedente).
    DosCommand = "COPY /B " & Chr$(34) & Percorso & "*.txt" & Chr$(34) & " " & Chr$(34) & PercorsoDest & NomeFile & Chr$(34)

    MyShell Environ("comspec") & " /c " & DosCommand, 0, True
End Function
' Cancella dalla cartella web classica della localita' i file piu' vecchi
' di 7 giorni (avanzi di manifestazioni precedenti nello stesso luogo).
' rev. 19/12/2026 (come DBMeeting): prima si usava ForFiles /s ... del @file
' lanciato nascosto e senza attendere. Con /s ForFiles passa anche le
' SOTTOCARTELLE: su una cartella "del" chiede conferma (S/N), ma la finestra
' era nascosta, quindi forfiles.exe + cmd.exe restavano appesi per sempre
' bloccando la cartella (in DBMeeting se ne contavano uno in piu' a ogni
' creazione dell'indice). Ora si fa tutto in VBA, nessun processo esterno:
' i file della cartella e delle sue sottocartelle dirette (turni tNN e
' clsocieta), mai le cartelle stesse. Un file che non si riesce a cancellare
' (es. aperto) si salta.
Function DeleteFileweb()
    Dim Percorso As String
    Dim Nome As String
    Dim daCancellare As New Collection
    Dim cartelle As New Collection
    Dim f As Variant, c As Variant

    Percorso = PercorsoDatabase & "AppoggioFile\web\" & NomefileLocalita & "\"
    If Dir(Percorso, vbDirectory) = "" Then Exit Function

    ' prima si raccolgono le cartelle (la principale + le sottocartelle),
    ' poi i file, poi si cancella (Dir non va usata mentre si cancella)
    cartelle.Add Percorso
    Nome = Dir(Percorso & "*", vbDirectory)
    Do While Len(Nome) > 0
        If Nome <> "." And Nome <> ".." Then
            If (GetAttr(Percorso & Nome) And vbDirectory) = vbDirectory Then cartelle.Add Percorso & Nome & "\"
        End If
        Nome = Dir
    Loop
    For Each c In cartelle
        Nome = Dir(c & "*.*", vbNormal + vbReadOnly + vbHidden)
        Do While Len(Nome) > 0
            daCancellare.Add c & Nome
            Nome = Dir
        Loop
    Next c

    On Error Resume Next                    ' file aperto o protetto: si salta
    For Each f In daCancellare
        If FileDateTime(f) < Now - 7 Then
            SetAttr f, vbNormal
            Kill f
        End If
    Next f
    On Error GoTo 0
End Function
Sub IndiceTurniHtml(ByVal nomeFileIndiceTurni As String, ByVal percorsoWeb As String)
On Error GoTo err_IndiceTurniHtml
    Dim qdfTurni As Object
    Dim rcsTurni As Object
    Dim PercorsoTurnoGareWeb As String
    Dim Turno As Integer
    Dim nomeFileIndiceGare As String
    Dim nomeFilefineCorpoIndiceGare As String
    Dim numFile As Integer
    Dim nomeFileGareTurnoHtml As String
    Dim flagUpload As Integer
    Dim linkClassificaSocieta As String
    Dim nomeFileClassificaSocietaWeb
    Dim NomeFileLoc As String
    Dim qdfLinkWebEsterni As Object
    Dim rcsLinkWebEsterni As Object
    Dim linkClassificaStaffettaVirtuale As String
    Dim nomeFileClassificaStaffettaVirtualeWeb As String
    Dim soloV2 As Boolean                  ' True = pagina con il solo link alla nuova pubblicazione

    ' rev. 27/12/2026 (Fabio): con la nuova pubblicazione (v2) accesa questa
    ' pagina, che ha l'indirizzo standard usato dal comitato, contiene SOLO il
    ' collegamento alla nuova pagina: niente turni, classifiche e link aggiuntivi,
    ' che si trovano gia' tutti di la'. Unica eccezione la classifica della
    ' staffetta virtuale (solo se prevista), che nella nuova pagina non c'e'.
    ' Per tornare indietro: vedi EMERGENZA in modPubblicazioneWeb.SoloPubblicazioneV2.
    soloV2 = SoloPubblicazioneV2()

    NomeFileLoc = NomefileLocalita()
    nomeFileClassificaSocietaWeb = NomeFileLoc & "_classificasocieta.htm"
    nomeFileClassificaStaffettaVirtualeWeb = NomeFileLoc & "_classificastaffettavirtuale.htm"
    Const Testata = "<!DOCTYPE html><html><head><meta charset=""ISO-8859-1""><title>Risultati Nuoto</title>" & vbCrLf & _
    "<meta name=""viewport"" content=""width=device-width, initial-scale=1"">" & vbCrLf & _
    "<link rel=""stylesheet"" href=""asset_risultati_web/css/style.css"">" & vbCrLf & _
    "<script type='text/javascript'>window.onload = function () {setTimeout('location.reload(false)', 120000);}</script>" & vbCrLf & _
    "</head><body><div class='container'>" & vbCrLf
    Const fineTestata = "</div>"
    Const inizioCorpo = "<a id='inizio'><div class='list-group'>"
    Const fineCorpo = "<script>window.onscroll=function(){scrollFunction()};function scrollFunction(){if(document.body.scrollTop > 20||document.documentElement.scrollTop>20){document.getElementById('myBtn').style.display ='block';}else{document.getElementById('myBtn').style.display='none';}}</script></div></body></html>"
    linkClassificaSocieta = "<a class='list-group-item list-group-item-action list-group-item-danger' href=" & nomeFileClassificaSocietaWeb & "><i class='icon-trophy'></i>&nbsp;&nbsp;&nbsp;Classifica Società</a>"
    linkClassificaStaffettaVirtuale = "<a class='list-group-item list-group-item-action list-group-item-danger' href=" & nomeFileClassificaStaffettaVirtualeWeb & "><i class='icon-trophy'></i>&nbsp;&nbsp;&nbsp;Classifica Staffetta Virtuale</a>"
    numFile = FreeFile
    Open nomeFileIndiceTurni For Output As #numFile
    Set qdfTurni = CurrentDb.QueryDefs("qryTurniPerLocalità")
    qdfTurni.Parameters("[IdLocalitàImp]") = Forms!ImpostaLocalitàMeeting!CercaLocalità
    Set rcsTurni = qdfTurni.OpenRecordset
    If Not rcsTurni.EOF Then
        Print #numFile, Testata
        Print #numFile, rcsTurni!DescLocalitaHtml
        Print #numFile, inizioCorpo
        ' rev. 19/12/2026: link alla nuova pagina risultati (v2), in cima all'elenco
        If PubblicazioneV2Attiva() Then Print #numFile, LinkPubblicazioneV2Html()
        Do Until rcsTurni.EOF Or soloV2     ' solo v2: elenco dei turni saltato
            Turno = rcsTurni!Turno
            PercorsoTurnoGareWeb = percorsoWeb & "t" & Format(Turno, "00") & "\"
            If Dir(PercorsoTurnoGareWeb, vbDirectory) = "" Then
                MkDir (PercorsoTurnoGareWeb)
                flagUpload = 1
            End If
            Print #numFile, rcsTurni!DescTurnoHtml
            nomeFileIndiceGare = "\00_indice.txt"
            nomeFilefineCorpoIndiceGare = "1000_fine_corpo.txt"
            Call IndiceGareHtml(PercorsoTurnoGareWeb, nomeFileIndiceGare, nomeFilefineCorpoIndiceGare, Turno, percorsoWeb)
            If flagUpload = 1 Then 'se il file indice del turno non esiste lo creo e faccio l'upload
                nomeFileGareTurnoHtml = NomeFileLoc & "_t" & Format(Turno, "00") & ".htm"
                Call UnisciFileweb(nomeFileGareTurnoHtml, PercorsoTurnoGareWeb, percorsoWeb)
                Call UploadFTP(percorsoWeb, nomeFileGareTurnoHtml, 1)
            End If
            rcsTurni.MoveNext
        Loop
        If Forms!LocalitàDati!StaffettaVirtuale Then
            Call ClassificaStaffettaVirtualeWeb(nomeFileClassificaStaffettaVirtualeWeb, NomeFileLoc, percorsoWeb)
            Print #numFile, linkClassificaStaffettaVirtuale & vbCrLf
        End If

        If Not soloV2 Then
            If Forms!LocalitàDati!CLSocietaWeb Then
                Print #numFile, linkClassificaSocieta & vbCrLf
            End If
            ' 26/12/2026: classifiche combinate a punti pubblicate (vuoto se non ce ne sono)
            Print #numFile, ClCombLinkHtml(percorsoWeb, NomeFileLoc)

            Set qdfLinkWebEsterni = CurrentDb.QueryDefs("qryLinkWebAggiuntivi")
            qdfLinkWebEsterni.Parameters("[forms]![LocalitàDati]![IdLocalità]") = Forms!LocalitàDati!IdLocalità
            Set rcsLinkWebEsterni = qdfLinkWebEsterni.OpenRecordset
            Do Until rcsLinkWebEsterni.EOF
                Print #numFile, "<a class='list-group-item list-group-item-action list-group-item-success' href=" & rcsLinkWebEsterni!LinkPath & " target=""_blank""><i class='icon-file-text2'></i>&nbsp;&nbsp;&nbsp;" & rcsLinkWebEsterni!LinkDesc & "</a>" & vbCrLf
                rcsLinkWebEsterni.MoveNext
            Loop
        End If
        Print #numFile, fineTestata & vbCrLf
        Print #numFile, fineCorpo
    End If
exit_IndiceTurniHtml:
    On Error Resume Next
    Close #numFile
    Set rcsTurni = Nothing
    Set qdfTurni = Nothing
    Set rcsLinkWebEsterni = Nothing
    Exit Sub
err_IndiceTurniHtml:
    GestisciErrore "IndiceTurniHtml"   ' revisione: messaggio + registro + ripristino avvisi (era: MsgBox Err.Description)
    Resume exit_IndiceTurniHtml
End Sub
Function catStaffetta(ByVal LimiteInf As Integer)
    Select Case LimiteInf
        Case 80 To 99
            catStaffetta = 99
        Case 100 To 119
            catStaffetta = 119
        Case 120 To 159
            catStaffetta = 159
        Case 160 To 199
            catStaffetta = 199
        Case 200 To 239
            catStaffetta = 239
        Case 240 To 279
            catStaffetta = 279
        Case 280 To 319
            catStaffetta = 319
        Case 320 To 359
            catStaffetta = 359
        Case 360 To 399
            catStaffetta = 399
    End Select
End Function
Function StaffetteAtletiDuplicati()
    DoCmd.OpenQuery "qryDuplicatiAtletiStaffetta"
End Function
Function ClassificaSocietaWeb(ByVal NomeFile As String, NomeFileLoc As String, percorsoWeb As String, Optional tipoClassifica As String = "")
    Dim cmdClSocietà As Object
    Dim rcsClsocietà As Object
    Dim CategoriaTempClSocietà As String
    Dim DescLocalità1 As String
    Dim DescLocalità2 As String
    Dim RecordGara
    Dim lunghezza As Integer
    Dim Differenza As Integer
    Dim Testata As String
    Dim numFile As Integer
    Dim a As String
    Dim i As Integer
    Dim DettaglioTitolo As String
    Dim DescLocalità As String
    Dim DescLocalità3 As String
    Dim Riga1DescLocalità As Integer
    Dim Riga2DescLocalità As Integer
    Dim Descreport As String
    Dim db As Object
    Dim QdfClSocietà As Object
    Dim tempfascia As Integer
    Dim PercorsoWebClSocieta As String
    Dim nomeFileTxtClSocieta As String
    Dim nomeFileFineCorpo As String
    Dim nomeFileClSocieta As String
    Dim nomeFileClassificaStaffettaVirtualeWeb As String

    PercorsoWebClSocieta = percorsoWeb & "clsocieta\"
    nomeFileTxtClSocieta = PercorsoWebClSocieta & NomeFile
    nomeFileFineCorpo = PercorsoWebClSocieta & "1000_FineClSocieta.txt"
    nomeFileClSocieta = NomeFileLoc & "_classificasocieta.htm"
    If Dir(PercorsoWebClSocieta, vbDirectory) = "" Then
        MkDir (PercorsoWebClSocieta)
    Else
        Call DeleteFileweb
    End If


    numFile = FreeFile
    DescLocalità = DLookup("Descrizione", "Località", "IdLocalità = " & Forms!ImpostaLocalitàMeeting!CercaLocalità)
    Riga1DescLocalità = InStr(1, DescLocalità, Chr(13))
    If Riga1DescLocalità <> 0 Then
        DescLocalità1 = Left(DescLocalità, Riga1DescLocalità - 1)
        Riga2DescLocalità = InStr(Riga1DescLocalità + 1, DescLocalità, Chr(13))
        If Riga2DescLocalità <> 0 Then
            DescLocalità2 = mID(DescLocalità, Riga1DescLocalità + 2, (Riga2DescLocalità - (Riga1DescLocalità + 2)))
            DescLocalità3 = mID(DescLocalità, Riga2DescLocalità + 2)
        Else
            DescLocalità2 = mID(DescLocalità, Riga1DescLocalità + 2)
            DescLocalità3 = ""
        End If
    Else
        DescLocalità1 = DescLocalità
        DescLocalità2 = ""
        DescLocalità3 = ""
    End If
    'Close numFile
    Open nomeFileTxtClSocieta For Output As #numFile
    'Print #numFile, Testata
    'Print #numFile, fineTestata
    If DCount("Società", "QryClassificaSocietà", "Punteggio > 0") > 0 Then
        Select Case TipoStampa
            Case 1
                DettaglioTitolo = "dopo " & DLookup("GaraTxt", "QryUltimaGaraTxt")
            Case 2
                DettaglioTitolo = "al termine del turno n." & Forms!ImpostaLocalitàMeeting!TurnoClSocietà
            Case Else
                DettaglioTitolo = "FINALE" '"dopo " & DLookup("GaraTxt", "QryUltimaGaraTxt")
        End Select

        If tipoClassifica <> "" Then
            Descreport = tipoClassifica
        Else
            Descreport = Forms!inizio!TipoPunteggio
        End If
        Set db = CurrentDb()
        Set QdfClSocietà = db.QueryDefs("QryClassificaSocietà")
        QdfClSocietà.Parameters("Forms!ImpostaLocalitàMeeting!CercaLocalità") = Forms!ImpostaLocalitàMeeting!CercaLocalità
        QdfClSocietà.Parameters("forms!LocalitàDati!EscludiOrgSocieta") = Forms!LocalitàDati!EscludiOrgSocieta
        QdfClSocietà.Parameters("forms!LocalitàDati!Organizzazione") = Forms!LocalitàDati!Organizzazione
        Set rcsClsocietà = QdfClSocietà.OpenRecordset
        Print #numFile, "---------------------------------------------------------------------------"
        Print #numFile, "- CLASSIFICA SOCIETA' " & Descreport & " " & DettaglioTitolo & " - "
        Print #numFile, "                                    Reg   Punt.   Oro Arg Bro Nga    Med"
        Print #numFile, "---------------------------------------------------------------------------"
        Do Until rcsClsocietà.EOF
            tempfascia = rcsClsocietà!IdFascia
            If rcsClsocietà!IdFascia > 0 Then
                Print #numFile, "   ---   " & rcsClsocietà!DescFascia & "   ---"
                Print #numFile, ""
            End If
            Do While rcsClsocietà!IdFascia = tempfascia
                If Not IsNull(rcsClsocietà!Piazzamento) Then
                    RecordGara = RecordGara & " "
                    lunghezza = Len(rcsClsocietà!Piazzamento)
                    Differenza = 3 - lunghezza
                    RecordGara = RecordGara & rcsClsocietà!Piazzamento & String(Differenza, " ") & " "
                    lunghezza = Len(rcsClsocietà!Società)
                    Differenza = 30 - lunghezza
                    If Differenza < 0 Then
                        RecordGara = RecordGara & Left(rcsClsocietà!Società, 30) & " "
                    Else
                        RecordGara = RecordGara & rcsClsocietà!Società & String(Differenza, " ") & " "
                    End If
                    lunghezza = Len(rcsClsocietà!Reg)
                    Differenza = 3 - lunghezza
                    If Differenza < 0 Then
                        RecordGara = RecordGara & Left(rcsClsocietà!Reg, 3) & " "
                    Else
                        RecordGara = RecordGara & rcsClsocietà!Reg & String(Differenza, " ") & " "
                    End If
                    Differenza = 9 - Len(Format(rcsClsocietà!Punteggio, "#.00"))
                    RecordGara = RecordGara & String(Differenza, " ") & Format(rcsClsocietà!Punteggio, "#.00") & " "
                    Differenza = 3 - Len(rcsClsocietà!Oro)
                    RecordGara = RecordGara & String(Differenza, " ") & Format(rcsClsocietà!Oro) & " "
                    Differenza = 3 - Len(rcsClsocietà!Argento)
                    RecordGara = RecordGara & String(Differenza, " ") & Format(rcsClsocietà!Argento) & " "
                    Differenza = 3 - Len(rcsClsocietà!Bronzo)
                    RecordGara = RecordGara & String(Differenza, " ") & Format(rcsClsocietà!Bronzo) & " "
                    Differenza = 3 - Len(rcsClsocietà!GareDisputate)
                    RecordGara = RecordGara & String(Differenza, " ") & Format(rcsClsocietà!GareDisputate) & " "
                    Differenza = 7 - Len(Format(rcsClsocietà!Media, "#.00"))
                    RecordGara = RecordGara & String(Differenza, " ") & Format(rcsClsocietà!Media, "#.00")
                    Print #numFile, RecordGara
                    RecordGara = Null
                    rcsClsocietà.MoveNext
                    If rcsClsocietà.EOF Then
                        Exit Do
                    End If
                Else
                    rcsClsocietà.MoveNext
                    If rcsClsocietà.EOF Then
                        Exit Do
                    End If
                End If
            Loop
        Loop
    Else
        Print #numFile, "----------------------------------------------------------------------------"
        Print #numFile, "   ---   CLASSIFICA SOCIETA' NON DISPONIBILE O NON ANCORA ELABORATA) ---  "
        Print #numFile, "----------------------------------------------------------------------------"
    End If
    Close #numFile
    'Open nomeFileFineCorpo For Output As #numFile
    'Print #numFile, fineCorpo
    'Close #numFile
    If Forms!LocalitàDati!CLSocietaWeb Then
        If Forms!LocalitàDati!StaffettaVirtuale Then
            nomeFileClassificaStaffettaVirtualeWeb = NomeFileLoc & "_classificastaffettavirtuale.htm"
            Call ClassificaStaffettaVirtualeWeb(nomeFileClassificaStaffettaVirtualeWeb, NomeFileLoc, percorsoWeb)
        End If
        ' rev. 27/12/2026: con la v2 accesa la pagina nel vecchio formato non si
        ' compone e non si carica (il testo scritto qui sopra resta solo sul PC)
        If Not SoloPubblicazioneV2() Then
            Call UnisciFileweb(nomeFileClSocieta, PercorsoWebClSocieta, percorsoWeb)
            Call UploadFTP(percorsoWeb, nomeFileClSocieta, 0)
        End If
        ' rev. 19/12/2026: classifica nella nuova pubblicazione (v2). Il numero con
        ' cui inizia NomeFile dice quale classifica e' (vedi ReportClassificaSocieta):
        ' 01 = master, 02 = agonisti, 03 = performance. Ognuna ha il suo file, cosi'
        ' una non cancella l'altra (la vecchia pagina le mostrava una sotto l'altra).
        If PubblicazioneV2Attiva() Then Call PubblicaClassificaSocietaV2(Trim$(Descreport & " " & DettaglioTitolo), Left$(NomeFile, 2))
    End If

Exit_ClassificaSocietaHtml:
    On Error Resume Next
    Close #numFile
    Set cmdClSocietà = Nothing
    Set rcsClsocietà = Nothing
    Exit Function
Err_ClassificaSocietaHtml:
    GestisciErrore "ClassificaSocietaWeb"   ' revisione: messaggio + registro + ripristino avvisi (era: MsgBox Err.Description)
    Resume Exit_ClassificaSocietaHtml
End Function
Function compilaLinkWebEsterni()
    DoCmd.OpenQuery "qryLinkWebAggiuntivi"
End Function
Sub TestataClSocietaHtml(ByVal percorsoClSocieta As String, ByVal nomeFileIndice As String, ByVal nomeFileFineCorpo As String)
On Error GoTo Err_TestataClSocietaHtml
    Dim Percorso As String
    Dim numFile As Integer
    Dim Testata As String
    Dim NomeFileLoc As String

    NomeFileLoc = NomefileLocalita
    Testata = "<!DOCTYPE html><html><head><meta charset=""ISO-8859-1""><title>Risultati Nuoto " & NomeFileLoc & " Classifica Societa</title>" & vbCrLf & _
      "<meta name=""viewport"" content=""width=device-width, initial-scale=1"">" & _
      "<link rel=""stylesheet"" href=""asset_risultati_web/css/style.css"">" & vbCrLf & _
      "<script type='text/javascript'>window.onload = function () {setTimeout('location.reload(false)', 120000);}</script>" & vbCrLf & _
      "</head><body><div class='container'><a id=""inizio""></a>" & vbCrLf & _
      "<a class='ritorno-turni' href=./" & NomeFileLoc & ".htm>MENU TURNI</a><pre>"
    Const fineCorpo = "</pre>" & vbCrLf & _
      "<a href='#inizio' title='Go to top' id='myBtn'>Inizio</a>" & vbCrLf & _
      "<script type='text/javascript'>window.onscroll=function(){scrollFunction()};function scrollFunction(){if(document.body.scrollTop>120||document.documentElement.scrollTop>120){document.getElementById('myBtn').style.display ='block';}else{document.getElementById('myBtn').style.display='none';}}</script></div></body></html>"
    numFile = FreeFile
    Open percorsoClSocieta & nomeFileIndice For Output As #numFile
    Print #numFile, Testata
    Close #numFile
    Open percorsoClSocieta & nomeFileFineCorpo For Output As #numFile
    Print #numFile, fineCorpo
    Close #numFile
Exit_TestataClSocietaHtml:
    On Error Resume Next
    Close #numFile
    Exit Sub
Err_TestataClSocietaHtml:
    GestisciErrore "TestataClSocietaHtml"   ' revisione: messaggio + registro + ripristino avvisi (era: MsgBox Err.Description)
    Resume Exit_TestataClSocietaHtml
End Sub
Function ElencoAtletiToExcel()
    Dim risposta As Integer
    Dim NomeFile As String
    Dim NomeFileModello As String
    Dim Percorso As String
    Dim StringaComando As String

    DoCmd.SetWarnings False
    NomeFile = NomefileLocalita & ".xls"
    NomeFile = PercorsoDatabase & "Appoggiofile\" & NomeFile
    If Dir(NomeFile) <> "" Then
        Kill NomeFile
    End If
    NomeFileModello = PercorsoDatabase & "modelli\ElencoAtletiLocalita.xls"
    FileCopy NomeFileModello, NomeFile
    DoCmd.TransferSpreadsheet acExport, acSpreadsheetTypeExcel9, "qryAtletiLocalitaExcel", NomeFile
    MsgBox "Attenzione!!!. L'elenco Atleti in formato xls è stato salvato all'interno della seguente percorso" & PercorsoDatabase & "AppoggioFile\...", vbInformation + vbOKOnly, "Percorso di salvataggio"
    MyShell Chr$(34) & NomeFile & Chr$(34), 1, 0
    Exit Function
err_ElencoAtletiToExcel_fileAperto:
    MsgBox "ATTENZIONE!!!" & vbCrLf & vbCrLf & "Probabilmente il file di excel risulta già aperto" _
    & vbCrLf & "CHIUDERE IL FILE PRIMA DELLA NUOVA ESPORTAZIONE", vbInformation + vbOKOnly, "File Aperto"
End Function
Function ImportaIscrizioniStaffetteXls()
On Error GoTo err_ImportaIscrizioniStaffetteXls
    Dim rcsIscrizionixls As Object
    Set rcsIscrizionixls = CreateObject("ADODB.Recordset")   ' late binding (era: As New ADODB.Recordset)
    Dim rcsElencoCampi As Object
    Dim rcsIscrizioni As Object
    Dim IndiceCampo As Variant
    Dim IndiceInizio As Integer
    Dim riga As String
    Dim Gara As String
    Dim Tempo As String
    Dim TipoFile As Integer
    Dim strIndice As String
    Dim ContatoreIscrizioni As Integer
    Dim risposta As Integer
    Dim InizioImportazione As Integer
    Dim ValoreCampo As String
    Dim i As Integer
    Dim RigaVuota As Integer
    Dim TipoAtleta As String
    Dim anomalia As Boolean
    Dim Societa As String
    Dim CodFiscale As String
    Dim TipoRiga As String
    Dim SessoStaffetta As String
    Dim CategoriaStaffetta As String
    Dim CategoriaStaffettaAtleti As String
    Dim SessoAtleta As String
    Dim Num As String
    Dim Anno1 As Integer
    Dim Anno2 As Integer
    Dim Anno3 As Integer
    Dim Anno4 As Integer
    Dim Nome1 As String
    Dim Nome2 As String
    Dim Nome3 As String
    Dim Nome4 As String
    Dim Cognome1 As String
    Dim Cognome2 As String
    Dim Cognome3 As String
    Dim Cognome4 As String
    Dim SessoAtleta1 As String
    Dim SessoAtleta2 As String
    Dim SessoAtleta3 As String
    Dim SessoAtleta4 As String
    Dim CodSocieta As String

    Const PrimoCampo As String = "Num"
    Const separatore As String = ";"
    Const sqlAccodaNomi1 As String = "INSERT INTO ImportIscrizioniNomiCampo (NomeCampo) SELECT Distanze.IdGara FROM Distanze"
    Const sqlAccodaNomi2 As String = "INSERT INTO ImportIscrizioniNomiCampo (NomeCampo) SELECT ImportIscrizioniNomiCampoFissi.NomeCampo FROM ImportIscrizioniNomiCampoFissi"
    Const sqlVerificaCampo As String = "SELECT ImportIscrizioniNomiCampo.NomeCampo FROM ImportIscrizioniNomiCampo WHERE ImportIscrizioniNomiCampo.NomeCampo="
    ImportaIscrizioniStaffetteXls = 2
    CodSocieta = [Forms]![Importaiscrizioni]![CodSocietà]
    If Forms!Importaiscrizioni!ImportaAgonisti = True Then
        TipoAtleta = "A"
    Else
        TipoAtleta = "M"
    End If

    'CurrentProject.Connection.Execute sqlAccodaNomi1
    CurrentProject.Connection.Execute sqlAccodaNomi2

    rcsIscrizionixls.Open "ImportIscrizioniXls", CurrentProject.Connection, adOpenKeyset, adLockOptimistic
    Do Until rcsIscrizionixls.EOF
        riga = ""
        For Each IndiceCampo In rcsIscrizionixls.Fields
            If Not (IndiceCampo = "" Or IsNull(IndiceCampo)) Then
                riga = riga & IndiceCampo & separatore & IndiceCampo.Name & separatore
            End If
        Next IndiceCampo
        riga = Replace(riga, " ", "")
        If InStr(1, riga, PrimoCampo, vbTextCompare) > 0 Then
            TipoFile = 2
            riga = Left(riga, Len(riga) - 1)
            'risposta = VerificaTestataIscrizioniXls(Riga) 'verifico la correttezza dell'intestazione
            'If Not risposta Then
                'ImportaIscrizioniStaffetteXls = 2
                'GoTo exit_ImportaIscrizioniStaffetteXls
            'End If
            Call ControlloCampi(riga, separatore)
            rcsIscrizionixls.MoveNext
            Do Until rcsIscrizionixls.EOF
                Set rcsElencoCampi = CreateObject("ADODB.Recordset")
                rcsElencoCampi.Open "qryImportIscrizioniRigaCampi", CurrentProject.Connection
                Do Until rcsElencoCampi.EOF
                    strIndice = rcsElencoCampi!indice
                    If IsNull(rcsIscrizionixls(strIndice)) Then
                        ValoreCampo = ""
                    Else
                        ValoreCampo = Trim(rcsIscrizionixls(strIndice))
                    End If
                    On Error Resume Next
                    Select Case Trim(rcsElencoCampi!nomeCampo)
                        Case "Num"
                            Num = ValoreCampo
                            If IsNumeric(ValoreCampo) Then
                                TipoRiga = "squadra"
                            Else
                                TipoRiga = "Atleta"
                            End If
                        Case "Cognome"
                            If TipoRiga = "atleta" Then
                                Select Case Num
                                Case "S1"
                                        Cognome1 = delSpazi(ValoreCampo)
                                        Cognome1 = StrConv(Cognome1, vbUpperCase)
                                Case "S2"
                                        Cognome2 = delSpazi(ValoreCampo)
                                        Cognome2 = StrConv(Cognome2, vbUpperCase)
                                Case "S3"
                                        Cognome3 = delSpazi(ValoreCampo)
                                        Cognome3 = StrConv(Cognome3, vbUpperCase)
                                Case "S4"
                                        Cognome4 = delSpazi(ValoreCampo)
                                        Cognome4 = StrConv(Cognome4, vbUpperCase)
                                End Select
                            End If
                        Case "Nome"
                            If TipoRiga = "atleta" Then
                                Select Case Num
                                Case "S1"
                                        Nome1 = delSpazi(ValoreCampo)
                                        Nome1 = StrConv(Nome1, vbUpperCase)
                                Case "S2"
                                        Nome2 = delSpazi(ValoreCampo)
                                        Nome2 = StrConv(Nome2, vbUpperCase)
                                Case "S3"
                                        Nome3 = delSpazi(ValoreCampo)
                                        Nome3 = StrConv(Nome3, vbUpperCase)
                                Case "S4"
                                        Nome4 = delSpazi(ValoreCampo)
                                        Nome4 = StrConv(Nome4, vbUpperCase)
                                End Select
                            End If
                        Case "Sesso"
                            If TipoRiga = "squadra" Then
                                SessoStaffetta = Trim(ValoreCampo)
                                If SessoStaffetta = "X" Then SessoStaffetta = "Z"
                            Else
                                If ValoreCampo = "" And SessoStaffetta <> "Z" Then
                                    ValoreCampo = SessoStaffetta
                                End If
                                Select Case Num
                                Case "S1"
                                        SessoAtleta1 = Trim(ValoreCampo)
                                Case "S2"
                                        SessoAtleta2 = Trim(ValoreCampo)
                                Case "S3"
                                        SessoAtleta3 = Trim(ValoreCampo)
                                Case "S4"
                                        SessoAtleta4 = Trim(ValoreCampo)
                                End Select
                            End If
                        Case "Anno"
                            If TipoRiga = "atleta" Then
                                Select Case Num
                                Case "S1"
                                        If ValoreCampo <> "" Then
                                            Anno1 = CInt(ValoreCampo)
                                        End If
                                Case "S2"
                                        If ValoreCampo <> "" Then
                                            Anno2 = CInt(ValoreCampo)
                                        End If
                                Case "S3"
                                        If ValoreCampo <> "" Then
                                            Anno3 = CInt(ValoreCampo)
                                        End If
                                Case "S4"
                                        If ValoreCampo <> "" Then
                                            Anno4 = CInt(ValoreCampo)
                                        End If
                                End Select
                            End If
                        Case "Gara"
                            If TipoRiga = "squadra" Then
                                Gara = ControlloCampoGara(ValoreCampo)
                            End If
                        Case "Tempo"
                            If TipoRiga = "squadra" Then
                                If ValoreCampo Like "0,*" Then
                                    Tempo = CDate(ValoreCampo)
                                    Tempo = Replace(Tempo, ".", " ")
                                Else
                                    Tempo = ValoreCampo
                                End If
                            End If
                        Case "Categoria"
                            If TipoRiga = "squadra" Then
                                CategoriaStaffetta = Left(ValoreCampo, 1)
                            End If
                    End Select
                    On Error GoTo err_ImportaIscrizioniStaffetteXls
                    rcsElencoCampi.MoveNext
                Loop
                rcsElencoCampi.Close
                Set rcsElencoCampi = Nothing
                If Num = "S4" Then
                    If Anno1 > 0 And Anno2 > 0 And Anno3 > 0 And Anno4 > 0 Then
                        If SessoAtleta1 = "" Then
                            SessoAtleta1 = Nz(DLookup("Sesso", "MeetingAtleti", "AnnoNascita=" & Anno1 & " AND Atleta=""" & Cognome1 & " " & Nome1 & """ AND CodSocietà = """ & CodSocieta & """"), "")
                        End If
                        If SessoAtleta2 = "" Then
                            SessoAtleta2 = Nz(DLookup("Sesso", "MeetingAtleti", "AnnoNascita=" & Anno2 & " AND Atleta=""" & Cognome2 & " " & Nome2 & """ AND CodSocietà = """ & CodSocieta & """"), "")
                        End If
                        If SessoAtleta3 = "" Then
                            SessoAtleta3 = Nz(DLookup("Sesso", "MeetingAtleti", "AnnoNascita=" & Anno3 & " AND Atleta=""" & Cognome3 & " " & Nome3 & """ AND CodSocietà = """ & CodSocieta & """"), "")
                        End If
                        If SessoAtleta4 = "" Then
                            SessoAtleta4 = Nz(DLookup("Sesso", "MeetingAtleti", "AnnoNascita=" & Anno4 & " AND Atleta=""" & Cognome4 & " " & Nome4 & """ AND CodSocietà = """ & CodSocieta & """"), "")
                        End If
                        CategoriaStaffettaAtleti = CatStaffettaIscrizioni(Anno1, Anno2, Anno3, Anno4, SessoAtleta1, SessoAtleta2, SessoAtleta3, SessoAtleta4, TipoAtleta)
                        If CategoriaStaffettaAtleti <> "" Then
                            CategoriaStaffetta = CategoriaStaffettaAtleti
                        End If
                    End If
                    InizioImportazione = 1
                    'RigaVuota = 0
                    If CategoriaStaffetta = "" Or Gara = "" Then
                        RigaVuota = RigaVuota + 1
                        Num = ""
                        SessoStaffetta = ""
                        CategoriaStaffetta = ""
                        SessoAtleta1 = ""
                        SessoAtleta2 = ""
                        SessoAtleta3 = ""
                        SessoAtleta4 = ""
                        Anno1 = 0
                        Anno2 = 0
                        Anno3 = 0
                        Anno4 = 0
                        Cognome1 = ""
                        Cognome2 = ""
                        Cognome3 = ""
                        Cognome4 = ""
                        Nome1 = ""
                        Nome2 = ""
                        Nome3 = ""
                        Nome4 = ""
                        Exit Do
                    End If
                    Set rcsIscrizioni = CurrentDb.OpenRecordset("ImportaIscrizioni")
                    Tempo = Replace(Tempo, """", " ")
                    Tempo = Replace(Tempo, "'", " ")
                    If SessoStaffetta = "" Then SessoStaffetta = SessoAtleta1
                    Call AggiungiIscrizioneStaffettaXls(rcsIscrizioni, Cognome1, Cognome2, Cognome3, Cognome4, Nome1, Nome2, Nome3, Nome4, SessoStaffetta, SessoAtleta1, SessoAtleta2, SessoAtleta3, SessoAtleta4, Anno1, Anno2, Anno3, Anno4, Tempo, Gara, TipoAtleta, Societa, CategoriaStaffetta)
                    ContatoreIscrizioni = ContatoreIscrizioni + 1
                    Num = ""
                    SessoStaffetta = ""
                    CategoriaStaffetta = ""
                    SessoAtleta1 = ""
                    SessoAtleta2 = ""
                    SessoAtleta3 = ""
                    SessoAtleta4 = ""
                    Anno1 = 0
                    Anno2 = 0
                    Anno3 = 0
                    Anno4 = 0
                    Cognome1 = ""
                    Cognome2 = ""
                    Cognome3 = ""
                    Cognome4 = ""
                    Nome1 = ""
                    Nome2 = ""
                    Nome3 = ""
                    Nome4 = ""
                    If Not rcsIscrizionixls.EOF Then
                        rcsIscrizionixls.MoveNext
                    Else
                        Exit Do
                    End If
                Else
                    If Not rcsIscrizionixls.EOF Then
                        rcsIscrizionixls.MoveNext
                    Else
                        Exit Do
                    End If
                End If
            Loop
            If RigaVuota > 3 Then Exit Do
        Else
            rcsIscrizionixls.Delete
        End If
        If Not rcsIscrizionixls.EOF Then
            rcsIscrizionixls.MoveNext
        Else
            Exit Do
        End If
    Loop
    If ContatoreIscrizioni = 0 Then
        MsgBox "ATTENZIONE!!!" & vbCrLf & vbCrLf & "NESSUNA ISCRIZIONE IMPORTATA." & vbCrLf & _
                "VERIFICARE CHE IL FILE EXCEL SIA CONFORME ALLE ISTRUZIONI DI COMPILAZIONE", _
                , "NESSUNA ISCRIZIONE IMPORTATA"
    Else
        Call ScartoColonneImpIscrizioni
        ImportaIscrizioniStaffetteXls = 0
    End If
exit_ImportaIscrizioniStaffetteXls:
    On Error Resume Next
    rcsIscrizionixls.Close
    Set rcsIscrizionixls = Nothing
    rcsIscrizioni.Close
    Set rcsIscrizioni = Nothing
    rcsElencoCampi.Close
    Set rcsElencoCampi = Nothing
    CurrentDb.Execute "delete * from ImportIscrizioniNomiCampo"
    CurrentDb.Execute "delete * from ImportIscrizioniRigaCampi"
    Exit Function
err_ImportaIscrizioniStaffetteXls:
    ImportaIscrizioniStaffetteXls = 2
    MsgBox "ATTENZIONE!!!" & vbCrLf & vbCrLf & "si è verificato un errore nell'importazione del file excel." & vbCrLf & _
    "Il messaggio di errore restituito dalla funzione è il seguente: " & _
    Format(Err.Description, ">")
    Resume exit_ImportaIscrizioniStaffetteXls
End Function
Function CatStaffettaIscrizioni(Anno1 As Integer, Anno2 As Integer, Anno3 As Integer, Anno4 As Integer, Sesso1 As String, Sesso2 As String, Sesso3 As String, Sesso4 As String, TipoAtleta As String)
    Dim Anni As Integer
    Dim Categoria1 As String
    Dim Categoria2 As String
    Dim Categoria3 As String
    Dim Categoria4 As String
    Dim OrdineCategoria As Integer
    Dim OrdineCategoriaTemp As Integer
    Dim NomeCampoCategoria As String
    Dim i As Integer
    Dim NomiCategorie

    Anni = Anno1 + Anno2 + Anno3 + Anno4
    If TipoAtleta = "M" Then
        Dim LimiteInf As Integer
        LimiteInf = Year(Now()) * 4 - Anni
        If Forms!inizio!Comitato = "Uisp" Then
            Select Case LimiteInf
                Case 56 To 67
                    CatStaffettaIscrizioni = 67
                Case 68 To 79
                    CatStaffettaIscrizioni = 79
                Case 80 To 119
                    CatStaffettaIscrizioni = 119
                Case 120 To 159
                    CatStaffettaIscrizioni = 159
                Case 160 To 199
                    CatStaffettaIscrizioni = 199
                Case 200 To 239
                    CatStaffettaIscrizioni = 239
                Case 240 To 279
                    CatStaffettaIscrizioni = 279
                Case 280 To 319
                    CatStaffettaIscrizioni = 319
                Case 320 To 999
                    CatStaffettaIscrizioni = 999
            End Select
        Else
            Select Case LimiteInf
                Case 80 To 99
                    CatStaffettaIscrizioni = 99
                Case 100 To 119
                    CatStaffettaIscrizioni = 119
                Case 120 To 159
                    CatStaffettaIscrizioni = 159
                Case 160 To 199
                    CatStaffettaIscrizioni = 199
                Case 200 To 239
                    CatStaffettaIscrizioni = 239
                Case 240 To 279
                    CatStaffettaIscrizioni = 279
                Case 280 To 319
                    CatStaffettaIscrizioni = 319
                Case 320 To 359
                    CatStaffettaIscrizioni = 359
                Case 360 To 399
                    CatStaffettaIscrizioni = 399
            End Select
        End If
    Else
        Dim CategorieAtletiStaff(1 To 4) As String
        CategorieAtletiStaff(1) = ""
        CategorieAtletiStaff(2) = ""
        CategorieAtletiStaff(3) = ""
        CategorieAtletiStaff(4) = ""
        If Anno1 > 0 And Sesso1 <> "" Then
            CategorieAtletiStaff(1) = DLookup("Categoria", "Categorie", "Sesso='" & Sesso1 & "' AND AnnoNascita=" & Anno1 & " AND TipoAtleta=""A""")
            If IsNumeric(Right(CategorieAtletiStaff(1), 1)) Then
                CategorieAtletiStaff(1) = Left(CategorieAtletiStaff(1), Len(CategorieAtletiStaff(1)) - 1)
            End If
        End If
        If Anno2 > 0 And Sesso2 <> "" Then
            CategorieAtletiStaff(2) = DLookup("Categoria", "Categorie", "Sesso='" & Sesso2 & "' AND AnnoNascita=" & Anno2 & " AND TipoAtleta=""A""")
            If IsNumeric(Right(CategorieAtletiStaff(2), 1)) Then
                CategorieAtletiStaff(2) = Left(CategorieAtletiStaff(2), Len(CategorieAtletiStaff(2)) - 1)
            End If
        End If
        If Anno3 > 0 And Sesso3 <> "" Then
            CategorieAtletiStaff(3) = DLookup("Categoria", "Categorie", "Sesso='" & Sesso3 & "' AND AnnoNascita=" & Anno3 & " AND TipoAtleta=""A""")
            If IsNumeric(Right(CategorieAtletiStaff(3), 1)) Then
                CategorieAtletiStaff(3) = Left(CategorieAtletiStaff(3), Len(CategorieAtletiStaff(3)) - 1)
           End If
        End If
        If Anno4 > 0 And Sesso4 <> "" Then
            CategorieAtletiStaff(4) = DLookup("Categoria", "Categorie", "Sesso='" & Sesso4 & "' AND AnnoNascita=" & Anno4 & " AND TipoAtleta=""A""")
            If IsNumeric(Right(CategorieAtletiStaff(4), 1)) Then
               CategorieAtletiStaff(4) = Left(CategorieAtletiStaff(4), Len(CategorieAtletiStaff(4)) - 1)
            End If
        End If
        OrdineCategoriaTemp = Nz(DLookup("Ordinamento", "DescCategorie", "categoria = '" & CategorieAtletiStaff(1) & "'"), 0)
        For i = 2 To 4
            NomeCampoCategoria = CategorieAtletiStaff(i)
            OrdineCategoria = Nz(DLookup("Ordinamento", "DescCategorie", "categoria = '" & NomeCampoCategoria & "'"), 0)
            If OrdineCategoriaTemp < OrdineCategoria Then
               OrdineCategoriaTemp = OrdineCategoria
            End If
        Next i
        If OrdineCategoriaTemp = 0 Then OrdineCategoriaTemp = 9999
        CatStaffettaIscrizioni = Nz(DLookup("Categoria", "DescCategorie", "Ordinamento = " & OrdineCategoriaTemp), "")
    End If
End Function
Function StaffetteConAtletiAnomali()
    Dim NomeFile As String
    Dim NomeFileModello As String
    Dim Percorso As String

    Percorso = PercorsoDatabase & "AppoggioFile\"
    NomeFile = Replace(Forms!LocalitàDati!Località, ".", "")
    NomeFile = Replace(NomeFile, "'", "")
    NomeFile = Replace(NomeFile, " ", "")
    NomeFile = Replace(NomeFile, """", "")
    NomeFile = Replace(NomeFile, "/", "-")
    NomeFile = Replace(NomeFile, "\", "-")
    NomeFile = Percorso & Format(NomeFile, ">") & "_StaffetteAtletiAnomali.xls"
    On Error GoTo err_StaffetteConAtletiAnomali_fileAperto
    If Dir(NomeFile) <> "" Then
        Kill NomeFile
    End If
    NomeFileModello = PercorsoDatabase & "modelli\" & "StaffetteConAtletiAnomali.xls"
    FileCopy NomeFileModello, NomeFile
    DoCmd.TransferSpreadsheet acExport, , "qryStaffetteAtletiNonDefiniti", NomeFile
    MsgBox "Attenzione!!!. L'elenco delle STAFFETTE CON ATLETI ANOMALI sono state salvate all'interno del seguente percorso" & PercorsoDatabase & "AppoggioFile\...", vbInformation + vbOKOnly, "Percorso di salvataggio"
    MyShell Chr$(34) & NomeFile & Chr$(34), 1, 0
exit_StaffetteConAtletiAnomali:
    On Error Resume Next
    Exit Function
err_StaffetteConAtletiAnomali_fileAperto:
    MsgBox "ATTENZIONE!!!" & vbCrLf & vbCrLf & "Probabilmente il file di excel risulta già aperto" _
    & vbCrLf & "CHIUDERE IL FILE PRIMA DELLA NUOVA ESPORTAZIONE", vbInformation + vbOKOnly, "File Aperto"
    Resume exit_StaffetteConAtletiAnomali
End Function

Public Function AggCatStaffettaMaster(LimiteInf As Integer)
    If Forms!inizio!Comitato = "Uisp" Then
        Select Case LimiteInf
            Case Is < 68
                AggCatStaffettaMaster = 67
            Case 68 To 79
                AggCatStaffettaMaster = 79
            Case 80 To 119
                AggCatStaffettaMaster = 119
            Case 120 To 159
                AggCatStaffettaMaster = 159
            Case 160 To 199
                AggCatStaffettaMaster = 199
            Case 200 To 239
                AggCatStaffettaMaster = 239
            Case 240 To 279
                AggCatStaffettaMaster = 279
            Case 280 To 319
                AggCatStaffettaMaster = 319
            Case 320 To 359
                AggCatStaffettaMaster = 359
            Case 360 To 399
                AggCatStaffettaMaster = 399
        End Select
    Else
        Select Case LimiteInf
            Case 80 To 99
                AggCatStaffettaMaster = 99
            Case 100 To 119
                AggCatStaffettaMaster = 119
            Case 120 To 159
                AggCatStaffettaMaster = 159
            Case 160 To 199
                AggCatStaffettaMaster = 199
            Case 200 To 239
                AggCatStaffettaMaster = 239
            Case 240 To 279
                AggCatStaffettaMaster = 279
            Case 280 To 319
                AggCatStaffettaMaster = 319
            Case 320 To 359
                AggCatStaffettaMaster = 359
            Case 360 To 399
                AggCatStaffettaMaster = 399
        End Select
    End If
End Function
Public Function AggCatStaffettaAgonisti(Categoria1 As String, Categoria2 As String, Categoria3 As String, Categoria4 As String)
    Dim NomeCampoCategoria(4) As String
    Dim OrdineCategoria As Integer
    Dim OrdineCategoriaTemp As Integer
    Dim i As Integer

    'If Categoria1 <> "D" And Categoria2 <> "D" And Categoria3 <> "D" And Categoria4 <> "D" Then
        'If (Not CategoriaStaffettaTxt = "A" Or IsNull(CategoriaStaffettaTxt)) And Me.Valida Then
    If IsNumeric(Right(Categoria1, 1)) Then
        NomeCampoCategoria(0) = Left(Categoria1, Len(Categoria1) - 1)
    Else
        NomeCampoCategoria(0) = Categoria1
    End If
    If IsNumeric(Right(Categoria2, 1)) Then
        NomeCampoCategoria(1) = Left(Categoria2, Len(Categoria2) - 1)
    Else
        NomeCampoCategoria(1) = Categoria2
    End If
    If IsNumeric(Right(Categoria3, 1)) Then
        NomeCampoCategoria(2) = Left(Categoria3, Len(Categoria3) - 1)
    Else
        NomeCampoCategoria(2) = Categoria3
    End If
    If IsNumeric(Right(Categoria4, 1)) Then
        NomeCampoCategoria(3) = Left(Categoria4, Len(Categoria4) - 1)
    Else
        NomeCampoCategoria(3) = Categoria4
    End If
    OrdineCategoriaTemp = DLookup("Ordinamento", "DescCategorie", "categoria = '" & NomeCampoCategoria(0) & "'")
    For i = 1 To 3
        OrdineCategoria = DLookup("Ordinamento", "DescCategorie", "categoria = '" & NomeCampoCategoria(i) & "'")
        If OrdineCategoriaTemp < OrdineCategoria Then
           OrdineCategoriaTemp = OrdineCategoria
        End If
    Next i
    AggCatStaffettaAgonisti = DLookup("Categoria", "DescCategorie", "Ordinamento = " & OrdineCategoriaTemp)
End Function
Function VisControlloStaffette()
    On Error Resume Next
    Dim Scheda1 As Form
    Set Scheda1 = Screen.ActiveForm
    If Err > 0 Or Scheda1.Name = "Inizio" Then
        DoCmd.OpenForm "ControlloStaffette", acFormDS
    Else
        Scheda1.Visible = False
        DoCmd.OpenForm "ControlloStaffette", acFormDS, , , , , Scheda1.Name
        Scheda1.Visible = False
    End If
End Function
Public Sub AggTempiFineBatterie()
    Call PTAggiornaPrevisione(CLng(Forms!LocalitàDati!IdLocalità))
End Sub
Function AssegnazioneCorsie()
    Dim Risultati As Object
    Set Risultati = CreateObject("ADODB.Recordset")   ' late binding (era: As New ADODB.Recordset)
    Dim i As Integer
    Dim IdGaraTemp As Integer
    Dim GruppoEtaTemp As Integer
    Dim BatteriaTemp As Integer
    Dim x As Integer
    Dim flagSpareggio As Boolean

    DoCmd.SetWarnings False
    CurrentDb.Execute "Delete * from ParametriSerie"
    CurrentDb.Execute "Delete * from PartentiPerBatteria"
    DoCmd.OpenQuery "cmdAccodaParametriNonEliminatorie1"
    DoCmd.OpenQuery "cmdAggPosizioneTempoIscrizione"
    DoCmd.OpenQuery "cmdAggBattNonEliminatorie1"
    DoCmd.OpenQuery "cmdAggBattNonEliminatorie1DuePerCorsia"
    DoCmd.OpenQuery "cmdAggBattNonEliminatorie2"
    CurrentDb.Execute "Delete * from ParametriSerie"

    Risultati.Open "QryAssegnazioneCorsie", CurrentProject.Connection, adOpenKeyset, adLockOptimistic
    Do Until Risultati.EOF
        IdGaraTemp = Risultati!IdGaraLocalità
        BatteriaTemp = Risultati!Batteria
        i = 1
        Do While IdGaraTemp = Risultati!IdGaraLocalità And BatteriaTemp = Risultati!Batteria
            Risultati!OrdinePartenza = i
            Risultati.Update
            Risultati.MoveNext
            i = i + 1
            If Risultati.EOF Then
                Exit Do
            End If
        Loop
    Loop
    Risultati.Close
    Set Risultati = Nothing
    DoCmd.OpenQuery "cmdAccodaPartentiPerBatteria"
    DoCmd.OpenQuery ("QCmdAggiornaCorsia")
    DoCmd.OpenQuery ("QCmdAggiornaCorsiaDueAtletiCorsia")
    CurrentDb.Execute "Delete * from PartentiPerBatteria"
End Function
Sub SerieCrono(NomeQryCrono As String)
On Error GoTo error_SerieCrono
    Dim qdfCrono As Object
    Dim rcsCrono As Object
    Set rcsCrono = CreateObject("ADODB.Recordset")   ' late binding (era: As New ADODB.Recordset)
    Dim turnoTemp As Integer
    Dim GaraTemp As Integer
    Dim GruppoEtaTemp As Integer
    Dim BatteriaTemp As Integer
    Dim i As Integer

    'Set qdfCrono = CurrentDb.QueryDefs("qryCrono")
    'qdfCrono.Parameters("Forms!ImpostaLocalitàMeeting!CercaLocalità") = Forms!ImpostaLocalitàMeeting!CercaLocalità
    'Set rcsCrono = qdfCrono.OpenRecordset
    rcsCrono.Open NomeQryCrono, CurrentProject.Connection, adOpenDynamic, adLockOptimistic
    Do Until rcsCrono.EOF
        turnoTemp = rcsCrono!Turno
        'If rcsCrono!ResetProgressivoCrono Then
            i = Forms!ProgrammaGareMeeting!CronoPartenza
        'End If
        Do While turnoTemp = rcsCrono!Turno
            GaraTemp = rcsCrono!GaraNum
            'GruppoEtaTemp = rcsCrono!GruppoEta
            BatteriaTemp = rcsCrono!BatteriaOrdine
            Do While rcsCrono!BatteriaOrdine = BatteriaTemp And rcsCrono!GaraNum = GaraTemp
                'rcsCrono.Edit
                rcsCrono!SerieCrono = i
                rcsCrono.Update
                rcsCrono.MoveNext
                If rcsCrono.EOF Then
                    Exit Do
                End If
            Loop
            i = i + 1
            If rcsCrono.EOF Then
                Exit Do
            End If
        Loop
        i = 1
        If rcsCrono.EOF Then
            Exit Do
        End If
    Loop
    DoCmd.OpenQuery "cmdAggSerieCronoMeetingIscrizioni"
    DoCmd.OpenQuery "cmdAggSerieCronoStaffette"
exit_SerieCrono:
    On Error Resume Next
    rcsCrono.Close
    Set rcsCrono = Nothing
    'Set qdfCrono = Nothing
    DoCmd.DeleteObject acTable, "SerieCronoAppoggio"
    Exit Sub
error_SerieCrono:
    GestisciErrore "SerieCrono"   ' revisione: messaggio + registro + ripristino avvisi (era: MsgBox Err.Description)
    Resume exit_SerieCrono
End Sub
Sub StampaProgramma()
    DoCmd.SetWarnings False
    CurrentDb.Execute "Delete * from StampaProgramma_Temp"
    Call AggTempiFineBatterie
    DoCmd.OpenQuery "cmdAccodaStampaProgramaGare"
    DoCmd.OpenQuery "cmdAccodaStampaProgramaStaffette"
    DoCmd.OpenQuery "cmdAggStampaProgrammaOraMinFineCronologico"
End Sub
Sub ResetBatterie()
    Dim cmdText As String
    Dim cmdText2 As String
    cmdText = "UPDATE (GareLocalità INNER JOIN MeetingIscrizioni ON GareLocalità.IdgaraLocalità = MeetingIscrizioni.IdGaraLocalità) INNER JOIN StampaProgramma ON GareLocalità.IdgaraLocalità = StampaProgramma.IdGaraLocalità SET MeetingIscrizioni.SerieCrono = 0, MeetingIscrizioni.Batteria = 0, MeetingIscrizioni.Serie = 0, MeetingIscrizioni.Corsia = 98, MeetingIscrizioni.OrdinePartenza = 0, MeetingIscrizioni.PosizioneTempoIscrizione = 0"
    cmdText = cmdText & " WHERE MeetingIscrizioni.IdLocalità=" & Forms!ImpostaLocalitàMeeting!CercaLocalità & " AND GareLocalità.Livello=""d"""
    CurrentDb.Execute cmdText
    'CurrentDb.Execute cmdText2
End Sub
Sub ResetBatterieStaffette()
    Dim cmdText As String
    cmdText = "UPDATE (GareLocalità INNER JOIN Staffette ON GareLocalità.IdgaraLocalità = Staffette.IdGaraLocalità) INNER JOIN StampaProgramma ON GareLocalità.IdgaraLocalità = StampaProgramma.IdGaraLocalità SET Staffette.Corsia = 98, Staffette.Serie = 0, Staffette.SerieCrono = 0"
    CurrentDb.Execute cmdText
End Sub
Sub AggiornaParziali()
    DoCmd.SetWarnings False
    CurrentDb.Execute "delete * from PassaggiCollegati"
    DoCmd.OpenQuery "cmdAccodaPassaggiCollegati"
    DoCmd.OpenQuery "cmdAggPassaggioPost"
    CurrentDb.Execute "delete * from PassaggiCollegati"
End Sub
Sub ClassificaStaffettaVirtuale()
On Error GoTo err_ClassificaStaffettaVirtuale
    Dim i As Integer

    DoCmd.SetWarnings False
    CurrentDb.Execute "Delete * from StaffettaVirtualePuntiTabTemp"
    CurrentDb.Execute "Delete * from StaffettaVirtualePuntiTabTempM"
    CurrentDb.Execute "Delete * from StaffettaVirtualePuntiTab"
    CurrentDb.Execute "delete * from StaffettaVirtualeNonValide"
    CurrentDb.Execute "delete * from StaffettaVirtualeClassifica"
    For i = 1 To 4
        DoCmd.OpenQuery "cmdAccodaStaffetteVirtualiTemp"
        DoCmd.OpenQuery "cmdAccodaStaffetteVirtualiTempM"
        DoCmd.OpenQuery "cmdAccodaStaffetteVirtuali"
        DoCmd.OpenQuery "cmdAccodaStaffetteVirtualiM"
        CurrentDb.Execute "Delete * from StaffettaVirtualePuntiTabTemp"
        CurrentDb.Execute "Delete * from StaffettaVirtualePuntiTabTempM"
    Next i
    DoCmd.OpenQuery "cmdAccodaStaffettaVirtualeNonValida"
    DoCmd.OpenQuery "cmdCancStaffettaVirtualeNonValida"
    DoCmd.OpenQuery "cmdAccodaStaffettaVirtualeClassifica"
    DoCmd.OpenQuery "cmdAggStaffettaVirtualeDescrizione"
    Call OrdinamentoClassificaStaffettaVirtuale
    DoCmd.OpenQuery "cmdStaffettaVirtualeCalcolaPunteggio"
    DoCmd.OpenQuery "cmdCreaStaffettaVirtuale_PunteggioSocieta"

exit_ClassificaStaffettaVirtuale:
    On Error Resume Next
    CurrentDb.Execute "delete * from StaffettaVirtualeNonValide"
    CurrentDb.Execute "Delete * from StaffettaVirtualePuntiTab"
    Exit Sub
err_ClassificaStaffettaVirtuale:
    GestisciErrore "ClassificaStaffettaVirtuale"   ' revisione: messaggio + registro + ripristino avvisi (era: MsgBox Err.Description)
    Resume exit_ClassificaStaffettaVirtuale
End Sub
Sub OrdinamentoClassificaStaffettaVirtuale()
    Dim db As Object
    Dim classificaStaffettaVirtualeQ As Object
    Dim Temp As Single
    Dim i As Integer
    Dim x As Integer
    Dim Sesso As String
    Dim SessoTemp As String
    Dim CategoriaTemp As String

    DoCmd.SetWarnings False
    DoCmd.Echo False
    Set db = CurrentDb()

    DoCmd.SetWarnings False

    Set classificaStaffettaVirtualeQ = db.OpenRecordset("QryStaffettaVirtualeClassifica")
    Do Until classificaStaffettaVirtualeQ.EOF
        SessoTemp = classificaStaffettaVirtualeQ!Sesso
        Do While classificaStaffettaVirtualeQ!Sesso = SessoTemp
            CategoriaTemp = classificaStaffettaVirtualeQ!Categoria
            i = 1
            Temp = 999999999
            Do While classificaStaffettaVirtualeQ!Categoria = CategoriaTemp
                If classificaStaffettaVirtualeQ!puntiTabellari < Temp Then
                    x = i
                    classificaStaffettaVirtualeQ.Edit
                    classificaStaffettaVirtualeQ!Posizione = x
                    classificaStaffettaVirtualeQ.Update
                    Temp = classificaStaffettaVirtualeQ!puntiTabellari
                Else
                    classificaStaffettaVirtualeQ.Edit
                    classificaStaffettaVirtualeQ!Posizione = x
                    classificaStaffettaVirtualeQ.Update
                End If
                i = i + 1
                classificaStaffettaVirtualeQ.MoveNext
                If classificaStaffettaVirtualeQ.EOF Then
                    Exit Do
                End If
            Loop
            If classificaStaffettaVirtualeQ.EOF Then
                Exit Do
            End If
        Loop
    Loop
    classificaStaffettaVirtualeQ.Close
    DoCmd.Echo True
End Sub
Function ClassificaStaffettaVirtualeWeb(ByVal NomeFile As String, NomeFileLoc As String, percorsoWeb As String)
    Dim rcsStaffettaVirtuale As Object
    Dim CategoriaTemp As String
    Dim DescLocalità1 As String
    Dim DescLocalità2 As String
    Dim RecordGara
    Dim lunghezza As Integer
    Dim Differenza As Integer
    Dim Testata As String
    Dim numFile As Integer
    Dim i As Integer
    Dim DettaglioTitolo As String
    Dim SessoTemp As String
    Dim DescSesso As String
    Dim PosizioneDesc As Integer
    Dim DescLocalità As String
    Dim DescLocalità3 As String
    Dim Riga1DescLocalità As Integer
    Dim Riga2DescLocalità As Integer
    Dim Descreport As String
    Dim TipoAtletaTemp As String
    Dim DescTipoAtleta As String

    Testata = "<!DOCTYPE html><html><head><meta charset=""ISO-8859-1""><title>Risultati Nuoto - classifica staffette virtuali</title>" & vbCrLf & _
      "<meta name=""viewport"" content=""width=device-width, initial-scale=1"">" & _
      "<style type='text/css'>" & vbCrLf & _
      "body {font-family:arial;}" & vbCrLf & _
      ".menu {font-size:1.1em;}" & vbCrLf & _
      ".grassetto {font-weight:bold}" & vbCrLf & _
      "a:link{color:#0040ff;} a:visited{color:#0040ff;} a:hover{color:#ff00ff;}" & vbCrLf & _
      ".collegamenti {font-size:0.75em;}" & vbCrLf & _
      "a.ritorno-turni:link, a.ritorno-turni:visited {background-color: #f44336;color: white;padding: 5px 5px;text-align: center;text-decoration: none;display: inline-block;}" & vbCrLf & _
      "a.ritorno-turni:hover, a.ritorno-turni:active {background-color: red;}" & vbCrLf & _
      "p {margin-left: 0.3em;}" & vbCrLf & _
      "pre {overflow:auto;}" & vbCrLf & _
      "</style><script type='text/javascript'>window.onload = function () {setTimeout('location.reload(false)', 120000);}</script>" & vbCrLf & _
      "</head><body><div class=""menu""><a id=""inizio""></a>" & vbCrLf & _
      "<p><a class=""collegamenti ritorno-turni"" href=./" & NomeFileLoc & ".htm>MENU TURNI</a></span></p>"
    Const fineTestata = "</div><pre>"
    Const fineCorpo = "</pre></body></html>"
    numFile = FreeFile
    DescLocalità = DLookup("Descrizione", "Località", "IdLocalità = " & Forms!ImpostaLocalitàMeeting!CercaLocalità)
    Riga1DescLocalità = InStr(1, DescLocalità, Chr(13))
    If Riga1DescLocalità <> 0 Then
        DescLocalità1 = Left(DescLocalità, Riga1DescLocalità - 1)
        Riga2DescLocalità = InStr(Riga1DescLocalità + 1, DescLocalità, Chr(13))
        If Riga2DescLocalità <> 0 Then
            DescLocalità2 = mID(DescLocalità, Riga1DescLocalità + 2, (Riga2DescLocalità - (Riga1DescLocalità + 2)))
            DescLocalità3 = mID(DescLocalità, Riga2DescLocalità + 2)
        Else
            DescLocalità2 = mID(DescLocalità, Riga1DescLocalità + 2)
            DescLocalità3 = ""
        End If
    Else
        DescLocalità1 = DescLocalità
        DescLocalità2 = ""
        DescLocalità3 = ""
    End If
    Close #numFile
    Open percorsoWeb & NomeFile For Output As #numFile
    Print #numFile, Testata
    Print #numFile, fineTestata
    If DCount("Società", "qryStaffettaVirtualeClassifica", "Punteggio > 0") > 0 Then
        Select Case TipoStampa
            Case 1
                DettaglioTitolo = "dopo " & DLookup("GaraTxt", "QryUltimaGaraTxt")
            Case 2
                DettaglioTitolo = "al termine del turno n." & Forms!ImpostaLocalitàMeeting!TurnoClSocietà
        End Select
        Set rcsStaffettaVirtuale = CurrentDb.OpenRecordset("qryStaffettaVirtualeClassifica")
        SessoTemp = rcsStaffettaVirtuale!Sesso
        TipoAtletaTemp = rcsStaffettaVirtuale!TipoAtleta
        CategoriaTemp = rcsStaffettaVirtuale!Categoria
        DescSesso = IIf(SessoTemp = "F", "Femmine", IIf(SessoTemp = "M", "Maschi", "Mista"))
        DescTipoAtleta = IIf(TipoAtletaTemp = "A", "Agonisti", "Master")
        Print #numFile, " - CLASSIFICA STAFF. VIRTUALI " & DescTipoAtleta & " " & DescSesso & " " & DettaglioTitolo & " -"
        Print #numFile, "----------------------------------------------------------------------------"
        Print #numFile, ""
       Do Until rcsStaffettaVirtuale.EOF
            If SessoTemp = rcsStaffettaVirtuale!Sesso Then
                If CategoriaTemp <> rcsStaffettaVirtuale!Categoria Then
                    CategoriaTemp = rcsStaffettaVirtuale!Categoria
                    Print #numFile, ""
                    Print #numFile, ""
                End If
                RecordGara = RecordGara & " "
                lunghezza = Len(rcsStaffettaVirtuale!Posizione)
                Differenza = 3 - lunghezza
                RecordGara = RecordGara & rcsStaffettaVirtuale!Posizione & String(Differenza, " ") & " "

                lunghezza = Len(rcsStaffettaVirtuale!Categoria)
                Differenza = 4 - lunghezza
                If Differenza < 0 Then
                    RecordGara = RecordGara & Left(rcsStaffettaVirtuale!Categoria, 4) & " "
                Else
                    RecordGara = RecordGara & rcsStaffettaVirtuale!Categoria & String(Differenza, " ") & " "
                End If

                lunghezza = Len(rcsStaffettaVirtuale!Società)
                Differenza = 40 - lunghezza
                If Differenza < 0 Then
                    RecordGara = RecordGara & Format(Left(rcsStaffettaVirtuale!Società, 40), ">") & " "
                Else
                    RecordGara = RecordGara & rcsStaffettaVirtuale!Società & String(Differenza, " ") & " "
                End If
                RecordGara = RecordGara & rcsStaffettaVirtuale!Regione & " "

                Differenza = 2 - Len(Format(rcsStaffettaVirtuale!Punteggio, "##"))
                RecordGara = RecordGara & String(Differenza, " ") & Format(rcsStaffettaVirtuale!Punteggio, "##") & " "
                RecordGara = RecordGara & "(P.Tab. " & Format(rcsStaffettaVirtuale!puntiTabellari, "#,##0") & ")"
                Print #numFile, RecordGara
                PosizioneDesc = InStr(rcsStaffettaVirtuale!DescStaffetta, ",")
                PosizioneDesc = InStr(PosizioneDesc + 1, rcsStaffettaVirtuale!DescStaffetta, ",")
                Print #numFile, ""
                Print #numFile, "     " & Left(rcsStaffettaVirtuale!DescStaffetta, PosizioneDesc)
                Print #numFile, "     " & mID(rcsStaffettaVirtuale!DescStaffetta, PosizioneDesc + 2)
                Print #numFile, "----------------------------------------------------------------------------"
                RecordGara = Null
                rcsStaffettaVirtuale.MoveNext
            Else
                TipoAtletaTemp = rcsStaffettaVirtuale!TipoAtleta
                DescTipoAtleta = IIf(TipoAtletaTemp = "A", "Agonisti", "Master")
                SessoTemp = rcsStaffettaVirtuale!Sesso
                CategoriaTemp = rcsStaffettaVirtuale!Categoria
                DescSesso = IIf(SessoTemp = "F", "Femmine", IIf(SessoTemp = "M", "Maschi", "Mista"))
                Print #numFile, ""
                Print #numFile, ""
                Print #numFile, " - CLASSIFICA STAFF. VIRTUALI " & DescTipoAtleta & " " & DescSesso & " " & DettaglioTitolo & " -"
                Print #numFile, "----------------------------------------------------------------------------"
            End If
        Loop
    Else
        Print #numFile, "----------------------------------------------------------------------------"
        Print #numFile, " --- CLASSIFICA STAFFETTE VIRTUALI NON DISPONIBILE O NON ANCORA ELABORATA)---  "
        Print #numFile, "----------------------------------------------------------------------------"
    End If

    Print #numFile, fineCorpo
    Close #numFile
    Call UploadFTP(percorsoWeb, NomeFile, 0)

Exit_ClassificaStaffettaVirtualeWeb:
    On Error Resume Next
    Close #numFile
    Set rcsStaffettaVirtuale = Nothing
    Exit Function
Err_ClassificaStaffettaVirtualeWeb:
    GestisciErrore "ClassificaStaffettaVirtualeWeb"   ' revisione: messaggio + registro + ripristino avvisi (era: MsgBox Err.Description)
    Resume Exit_ClassificaStaffettaVirtualeWeb
End Function
Function ApriGruppiCategorie()
    Dim db As Object
    Dim qdfGruppiCategorie As Object
    Dim rcsGruppiCategorie As Object
    Dim intRisposta As Integer

    Set db = CurrentDb()
    Set qdfGruppiCategorie = db.QueryDefs("qryGruppiCategorie")
    qdfGruppiCategorie.Parameters("[forms]![LocalitàDati]![IdLocalità]") = Forms!LocalitàDati!IdLocalità
    Set rcsGruppiCategorie = qdfGruppiCategorie.OpenRecordset()
    If rcsGruppiCategorie.EOF Then
        DoCmd.OpenQuery "cmdAccodaGruppiCategorie"
    End If
    intRisposta = ApriForm("frmGruppiCategorie")
End Function
Function ClassificaGruppiCat(ByRef Id As Long)
    Dim db As Object
    Dim RisultatiQ As Object
    Dim Risultati As Object
    Dim QdfPunteggi As Object
    Dim Temp As Single
    Dim i As Integer
    Dim x As Integer
    Dim Ristampa As Boolean
    Dim DocName As String
    Dim risposta As Integer
    Dim Sesso As String
    Dim SessoTemp As String
    Dim intGruppoCatTemp As Integer
    Dim Messaggio As String

    If DCount("CodiceAtleta", "QryRisultati", "IdGaraLocalità = " & Id & " and Esitogara <> 2") = 0 Then
        Beep
        Messaggio = "Nessun Risultato valido da stampare: inserire almeno un risultato ed il relativo tempo gara"
        MsgBox Messaggio
        Exit Function
    End If

    DoCmd.SetWarnings False
    DoCmd.Echo False
    DocName = "ReportRisultati"
    Set db = CurrentDb()

    DoCmd.SetWarnings False

    Set RisultatiQ = db.QueryDefs("QryRisultatiClGruppiCategorie")
    RisultatiQ.Parameters("GaraImp") = Id
    Set Risultati = RisultatiQ.OpenRecordset()
    Do Until Risultati.EOF
        SessoTemp = Risultati!Sesso
        Do While Risultati!Sesso = SessoTemp
            intGruppoCatTemp = Risultati!GruppoCategoria
            i = 1
            Temp = 0
            Do While Risultati!GruppoCategoria = intGruppoCatTemp
                If Risultati!TempoGara > Temp Then
                    x = i
                    Risultati.Edit
                    Risultati!PiazzGruppoCat = x
                    Risultati.Update
                    Temp = Risultati!TempoGara
                Else
                    Risultati.Edit
                    Risultati!PiazzGruppoCat = x
                    Risultati.Update
                End If
                i = i + 1
                Risultati.MoveNext
                If Risultati.EOF Then
                    Exit Do
                End If
            Loop
            If Risultati.EOF Then
                Exit Do
            End If
        Loop
    Loop
    RisultatiQ.Close
    Risultati.Close
    DoCmd.Echo True
End Function
Function ClassificaGruppiCatPunti(ByRef Id As Long)
    Dim db As Object
    Dim RisultatiQ As Object
    Dim Risultati As Object
    Dim QdfPunteggi As Object
    Dim Temp As Single
    Dim i As Integer
    Dim x As Integer
    Dim Ristampa As Boolean
    Dim DocName As String
    Dim risposta As Integer
    Dim Sesso As String
    Dim SessoTemp As String
    Dim intGruppoCatTemp As Integer
    Dim Messaggio As String

    If DCount("CodiceAtleta", "QryRisultati", "IdGaraLocalità = " & Id & " and Esitogara <> 2") = 0 Then
        Beep
        Messaggio = "Nessun Risultato valido da stampare: inserire almeno un risultato ed il relativo tempo gara"
        MsgBox Messaggio
        Exit Function
    End If

    DoCmd.SetWarnings False
    DoCmd.Echo False
    DocName = "ReportRisultati"
    Set db = CurrentDb()

    DoCmd.SetWarnings False

    Set RisultatiQ = db.QueryDefs("QryRisultatiClGruppiCategorie")
    RisultatiQ.Parameters("GaraImp") = Id
    Set Risultati = RisultatiQ.OpenRecordset()
    Do Until Risultati.EOF
        SessoTemp = Risultati!Sesso
        Do While Risultati!Sesso = SessoTemp
            intGruppoCatTemp = Risultati!GruppoCategoria
            i = 1
            Temp = 0
            Do While Risultati!GruppoCategoria = intGruppoCatTemp
                If Risultati!TempoGara > Temp Then
                    x = i
                    Risultati.Edit
                    Risultati!PiazzGruppoCat = x
                    Risultati.Update
                    Temp = Risultati!TempoGara
                Else
                    Risultati.Edit
                    Risultati!PiazzGruppoCat = x
                    Risultati.Update
                End If
                i = i + 1
                Risultati.MoveNext
                If Risultati.EOF Then
                    Exit Do
                End If
            Loop
            If Risultati.EOF Then
                Exit Do
            End If
        Loop
    Loop
    RisultatiQ.Close
    Risultati.Close
    DoCmd.Echo True
End Function
Function AssegnazioneCorsieStaffette()
    Dim Risultati As Object
    Set Risultati = CreateObject("ADODB.Recordset")   ' late binding (era: As New ADODB.Recordset)
    Dim i As Integer
    Dim IdGaraTemp As Integer
    Dim BatteriaTemp As Integer

    DoCmd.SetWarnings False
    CurrentDb.Execute "Delete * from ParametriSerie"
    DoCmd.OpenQuery "cmdAccodaParametriNonEliminatorie3"
    Call OrdinamentoStaffette
    DoCmd.OpenQuery "cmdAggPosizioneTempo1Staff"
    DoCmd.OpenQuery "cmdAggBattNonEliminatorie1Staff"
    DoCmd.OpenQuery "cmdAggBattNonEliminatorie2Staff"
    CurrentDb.Execute "Delete * from ParametriSerie"

    Risultati.Open "QryAssegnazioneCorsieStaffette", CurrentProject.Connection, adOpenKeyset, adLockOptimistic
    Do Until Risultati.EOF
        IdGaraTemp = Risultati!IdGaraLocalità
        BatteriaTemp = Risultati!serie
        i = 1
        Do While IdGaraTemp = Risultati!IdGaraLocalità And BatteriaTemp = Risultati!serie
            Risultati!OrdinePartenza = i
            Risultati.Update
            Risultati.MoveNext
            i = i + 1
            If Risultati.EOF Then
                Exit Do
            End If
        Loop
    Loop
    Risultati.Close
    Set Risultati = Nothing
    DoCmd.OpenQuery ("QCmdAggiornaCorsiaStaffette")
End Function
Sub OrdinamentoStaffette()
On Error GoTo err_OrdinamentoStaffette
    Dim db As Object
    Dim qdfOrdinamentoStaffette As Object
    Dim rcsOrdinamentoStaffette As Object
    Dim IdGaraLocalitaTemp As Long
    Dim i As Integer
    Dim descErrore As String

    Set db = CurrentDb
    Set qdfOrdinamentoStaffette = db.QueryDefs("qryOrdinamentoStaffette")
    qdfOrdinamentoStaffette.Parameters("Forms!ImpostalocalitàMeeting!CercaLocalità") = Forms!ImpostaLocalitàMeeting!CercaLocalità
    Set rcsOrdinamentoStaffette = qdfOrdinamentoStaffette.OpenRecordset()
    Do Until rcsOrdinamentoStaffette.EOF
        IdGaraLocalitaTemp = rcsOrdinamentoStaffette!IdGaraLocalità
        i = 0
        Do While IdGaraLocalitaTemp = rcsOrdinamentoStaffette!IdGaraLocalità
            i = i + 1
            rcsOrdinamentoStaffette.Edit
            rcsOrdinamentoStaffette!PosizioneTempoIscrizione = i
            rcsOrdinamentoStaffette.Update
            rcsOrdinamentoStaffette.MoveNext
            If rcsOrdinamentoStaffette.EOF Then
                Exit Do
            End If
        Loop
        If rcsOrdinamentoStaffette.EOF Then
            Exit Do
        End If
    Loop
exit_OrdinamentoStaffette:
    On Error Resume Next
    Set rcsOrdinamentoStaffette = Nothing
    Set qdfOrdinamentoStaffette = Nothing
    Exit Sub
err_OrdinamentoStaffette:
    descErrore = Err.Description & " - Sub OrdinamentoStaffette"
    MsgBox descErrore
    Resume exit_OrdinamentoStaffette
End Sub
Function aggiornaTurno50sl()
On Error GoTo err_aggiornaTurno50sl
    Dim Messaggio As String
    Dim descErrore As String

    CurrentDb.Execute "DELETE * FROM AtletiTurnoGaraNo50sl WHERE AtletiTurnoGaraNo50sl!FlagManuale=0"

    DoCmd.SetWarnings False
    DoCmd.OpenQuery "cmdCancellaIscrizione50slNoTurno2"
    DoCmd.OpenQuery "cmdAccodaAtletiTurnoGaraNo50sl"
    DoCmd.OpenQuery "cmdAggiornaTurnoGara50sl"
    Beep
    Messaggio = "Aggiornamento turno gara 50sl aggiornato"
    MsgBox Messaggio
exit_aggiornaTurno50sl:
    On Error Resume Next
    CurrentDb.Execute "DELETE * FROM AtletiTurnoGaraNo50sl WHERE AtletiTurnoGaraNo50sl.FlagManuale=False"
    Exit Function
err_aggiornaTurno50sl:
    descErrore = Err.Description & " - Function aggiornaTurno50sl"
    MsgBox descErrore
    Resume exit_aggiornaTurno50sl
End Function
Function ClassificaStagionaleMasterSpeed()
    Dim db As Object
    Dim qdfClassifica As Object
    Dim rcsClassifica As Object
    Dim k As Integer
    Dim i As Integer
    Dim x As Integer
    Dim Temp As Long
    Dim tempfascia As Integer
    Dim risposta As Integer

    DoCmd.SetWarnings False
    CurrentDb.Execute "DELETE * FROM ClassificaStagionale"
    Set db = CurrentDb()
    Forms!inizio!Parametro1 = UltimaDataStagione
    Call AggFasceUisp
    DoCmd.OpenQuery ("CmdClassificaSpeedMaster")
    Set rcsClassifica = db.OpenRecordset("ClassificaStagionale")
    If Not rcsClassifica.EOF Then
        Do Until rcsClassifica.EOF
            i = 0
            Temp = 99999999
            tempfascia = Nz(rcsClassifica!IdFascia, 0)
            Do While rcsClassifica!IdFascia = tempfascia
                i = i + 1
                If rcsClassifica!Punteggio < Temp Then
                    x = i
                    Temp = rcsClassifica!Punteggio
                    rcsClassifica.Edit
                    rcsClassifica!Piazzamento = i
                    rcsClassifica.Update
                Else
                    rcsClassifica.Edit
                    rcsClassifica!Piazzamento = x
                    rcsClassifica.Update
                End If
                rcsClassifica.MoveNext
                If rcsClassifica.EOF Then
                    Exit Do
                End If
            Loop
        Loop
        rcsClassifica.Close
        Dim DocName As String
        DocName = "ClassificaStagionale"
        DoCmd.OpenReport DocName, A_PREVIEW, , , , "speed"
    Else
        Beep
        risposta = MsgBox("Attenzione classifica stagionale non stampabile.@Premere 'OK' per proseguire.", vbOKOnly, "Classifca non stampabile")
    End If
    DoCmd.SetWarnings True
End Function
Function ClassificaStagionaleTopMaster()
    Dim db As Object
    Dim qdfClassifica As Object
    Dim rcsClassifica As Object
    Dim k As Integer
    Dim i As Integer
    Dim x As Integer
    Dim Temp As Long
    Dim tempfascia As Integer
    Dim risposta As Integer

    DoCmd.SetWarnings False
    CurrentDb.Execute "DELETE * FROM ClassificaStagionale"
    CurrentDb.Execute "DELETE * FROM ClStagionaleSocietàSel"
    Set db = CurrentDb()
    Set qdfClassifica = db.QueryDefs("QCmdClassificaStagionaleFiltroTopMaster")
    qdfClassifica.Parameters("CampionatoImp") = 1
    For k = 1 To Forms!ClassificaStagionale!ProveValide
        CurrentDb.Execute "DELETE * FROM ClassificaStagionaleFiltro"
        qdfClassifica.Execute
        DoCmd.OpenQuery ("QCmdClStagionaleSel")
    Next k
    Forms!inizio!Parametro1 = UltimaDataStagione 'Forms!ClassificaStagionale!UltimaData
    Call AggFasceUisp
    DoCmd.OpenQuery ("QCmdClassificaStagionale")
    Set rcsClassifica = db.OpenRecordset("ClassificaStagionale")
    If Not rcsClassifica.EOF Then
        Do Until rcsClassifica.EOF
            i = 0
            tempfascia = rcsClassifica!IdFascia
            Do While rcsClassifica!IdFascia = tempfascia
                i = i + 1
                'If RcsClassifica!Punteggio < Temp Then
                    x = i
                    Temp = rcsClassifica!Punteggio
                    rcsClassifica.Edit
                    rcsClassifica!Piazzamento = i
                    rcsClassifica.Update
                'Else
                    'RcsClassifica.Edit
                    'RcsClassifica!Piazzamento = X
                    'RcsClassifica.Update
                'End If
                rcsClassifica.MoveNext
                If rcsClassifica.EOF Then
                    Exit Do
                End If
            Loop
        Loop
        rcsClassifica.Close
        qdfClassifica.Close
        Dim DocName As String
        DocName = "ClassificaStagionale"
        DoCmd.OpenReport DocName, A_PREVIEW
    Else
        Beep
        risposta = MsgBox("Attenzione classifica stagionale non stampabile.@Premere 'OK' per proseguire.", vbOKOnly, "Classifca non stampabile")
    End If
    DoCmd.SetWarnings True
End Function
Function ClassificaIndividualeSpeed()
    Dim db As Object
    Dim qdfClassifica As Object
    Dim rcsClassifica As Object
    Dim i As Integer
    Dim x As Integer
    Dim k As Integer
    Dim SessoTemp As String
    Dim CatTemp As Integer
    Dim PunteggioTemp As Double
    Dim OriTemp As Integer
    Dim TotGareValideTemp As Integer

    Set db = CurrentDb()
    db.Execute "Delete * from ClassificaIndividuale_MiglioriPunteggi"
    db.Execute "Delete * from ClassificaIndividuale_MiglioriPunteggi_Finale"
    db.Execute "Delete * from ClassificaIndividuale"
    DoCmd.OpenQuery "cmdAggIdGaraMeetingIscrizioni"
    'If Not IsNull(Me.UltimaData) Then
    DoCmd.SetWarnings False
    For k = 1 To 4
        db.Execute "Delete * from ClassificaIndividualeFiltro"
        DoCmd.OpenQuery "cmdClassificaIndividuale_filtro_speed"
        Set qdfClassifica = db.QueryDefs("cmdClassificaIndividuale_MiglioriPunteggi")
        qdfClassifica.Parameters("ImpNumGara") = k
        qdfClassifica.Execute
    Next k
    DoCmd.OpenQuery "cmdaccodaClassificaIndividuale_Finale"
    DoCmd.OpenQuery "cmdClassificaIndividualePuntiSpeed"
    Set rcsClassifica = db.OpenRecordset("qryClassificaIndividuale")
    Do Until rcsClassifica.EOF
        i = 0
        x = 0
        PunteggioTemp = 99999999
        SessoTemp = rcsClassifica!Sesso
        CatTemp = rcsClassifica!Categoria
        TotGareValideTemp = 1000
        Do While SessoTemp = rcsClassifica!Sesso And CatTemp = rcsClassifica!Categoria
            i = i + 1
            If rcsClassifica!Punti < PunteggioTemp Then
                x = i
            End If
            PunteggioTemp = rcsClassifica!Punti
            rcsClassifica.Edit
            rcsClassifica!Piazzamento = x
            rcsClassifica.Update
            rcsClassifica.MoveNext
            If rcsClassifica.EOF Then
                Exit Do
            End If
        Loop
    Loop
    db.Execute "Delete * from ClassificaIndividuale_MiglioriPunteggi"
End Function
Function ClassificaIndividualeTop()
    Dim db As Object
    Dim qdfClassifica As Object
    Dim rcsClassifica As Object
    Dim i As Integer
    Dim x As Integer
    Dim k As Integer
    Dim SessoTemp As String
    Dim CatTemp As Integer
    Dim PunteggioTemp As Double
    Dim OriTemp As Integer
    Dim TotGareValideTemp As Integer

    Set db = CurrentDb()
    db.Execute "Delete * from ClassificaIndividuale_MiglioriPunteggi"
    db.Execute "Delete * from ClassificaIndividuale_MiglioriPunteggi_Finale"
    db.Execute "Delete * from ClassificaIndividuale"
    DoCmd.OpenQuery "cmdAggIdGaraMeetingIscrizioni"
    DoCmd.SetWarnings False

    db.Execute "Delete * from ClassificaIndividualeFiltro"
    DoCmd.OpenQuery "cmdClassificaIndividuale_50"
    Set qdfClassifica = db.QueryDefs("cmdClassificaIndividuale_MiglioriPunteggi")
    qdfClassifica.Parameters("ImpNumGara") = 1
    qdfClassifica.Execute

    db.Execute "Delete * from ClassificaIndividualeFiltro"
    DoCmd.OpenQuery "cmdClassificaIndividuale_100"
    Set qdfClassifica = db.QueryDefs("cmdClassificaIndividuale_MiglioriPunteggi")
    qdfClassifica.Parameters("ImpNumGara") = 2
    qdfClassifica.Execute

    db.Execute "Delete * from ClassificaIndividualeFiltro"
    DoCmd.OpenQuery "cmdClassificaIndividuale_200"
    Set qdfClassifica = db.QueryDefs("cmdClassificaIndividuale_MiglioriPunteggi")
    qdfClassifica.Parameters("ImpNumGara") = 3
    qdfClassifica.Execute

    db.Execute "Delete * from ClassificaIndividualeFiltro"
    DoCmd.OpenQuery "cmdClassificaIndividuale_400"
    Set qdfClassifica = db.QueryDefs("cmdClassificaIndividuale_MiglioriPunteggi")
    qdfClassifica.Parameters("ImpNumGara") = 4
    qdfClassifica.Execute

    DoCmd.OpenQuery "cmdaccodaClassificaIndividuale_Finale"
    DoCmd.OpenQuery "cmdClassificaIndividualePuntiSpeed"
    Set rcsClassifica = db.OpenRecordset("qryClassificaIndividuale")
    Do Until rcsClassifica.EOF
        i = 0
        x = 0
        PunteggioTemp = 99999999
        SessoTemp = rcsClassifica!Sesso
        CatTemp = rcsClassifica!Categoria
        TotGareValideTemp = 1000
        Do While SessoTemp = rcsClassifica!Sesso And CatTemp = rcsClassifica!Categoria
            i = i + 1
            If rcsClassifica!Punti < PunteggioTemp Then
                x = i
            End If
            PunteggioTemp = rcsClassifica!Punti
            rcsClassifica.Edit
            rcsClassifica!Piazzamento = x
            rcsClassifica.Update
            rcsClassifica.MoveNext
            If rcsClassifica.EOF Then
                Exit Do
            End If
        Loop
    Loop
    db.Execute "Delete * from ClassificaIndividuale_MiglioriPunteggi"
End Function
Function ClassificaIndividuale(tipoClassifica As String)
    On Error GoTo Error_ClassificaSintesi_speed
    Dim risposta As Integer
    Dim DocName As String

    DocName = "ClassificaIndividuale"
    DoCmd.SetWarnings False
    If tipoClassifica = "speed" Then
        risposta = ClassificaIndividualeSpeed()
        If risposta <> -1 Then
            DoCmd.OpenReport DocName, A_PREVIEW, , , , "speed"
        End If
    ElseIf tipoClassifica = "top" Then
        risposta = ClassificaIndividualeTop()
        If risposta <> -1 Then
            DoCmd.OpenReport DocName, A_PREVIEW, , , , "top"
        End If
    End If
Exit_ClassificaSintesi_speed:
    On Error Resume Next
    CurrentDb.Execute "Delete * from ClassificaIndividualefiltro"
    DoCmd.SetWarnings True
    Exit Function
Error_ClassificaSintesi_speed:
    DoCmd.Echo True
    RegistraEvento "Nuoto.ClassificaIndividuale", "Errore " & Err.Number & ": " & Err.Description   ' rev. 18/12/2026
    MsgBox Err.Description
    Resume Exit_ClassificaSintesi_speed
End Function
Function ResetPuntiBase()
    CurrentDb.Execute "DELETE ClSocietaAggiuntiva.IdLocalità, ClSocietaAggiuntiva.* FROM ClSocietaAggiuntiva WHERE ClSocietaAggiuntiva.IdLocalità = " & [Forms]![LocalitàDati]![IdLocalità]
    CurrentDb.Execute "DELETE PuntiBaseSocietà.IdLocalità, PuntiBaseSocietà.* FROM PuntiBaseSocietà WHERE PuntiBaseSocietà.IdLocalità = " & [Forms]![LocalitàDati]![IdLocalità]
End Function
Function EsportaClassificaSocieta(Optional tipoEsp As Integer = 0)
    Dim risposta As Integer
    Dim NomeFileLoc As String
    Dim NomeFileModello As String
    Dim Percorso As String
    Dim StringaComando As String

    risposta = ClassificaSocietà(1000, , , 2)
    If tipoEsp = 0 Then
        Percorso = PercorsoDatabase & "AppoggioFile\"
        NomeFileLoc = Percorso & NomefileLocalita() & "_EsportaClassificaSocieta.xls"
        On Error GoTo err_EsportaProgrammaInExcel_fileAperto
        If Dir(NomeFileLoc) <> "" Then
            Kill NomeFileLoc
        End If
        NomeFileModello = PercorsoDatabase & "\Modelli\EsportaClassificaSocieta_Ori.xls"
        FileCopy NomeFileModello, NomeFileLoc
        DoCmd.TransferSpreadsheet acExport, acSpreadsheetTypeExcel9, "qryEsportaClassificaSocieta", NomeFileLoc
        MsgBox "Attenzione!!!. La Classifica Società in formato xls è stata salvata all'interno della seguente percorso " & PercorsoDatabase & "AppoggioFile\...", vbInformation + vbOKOnly, "Percorso di salvataggio"
        MyShell Chr$(34) & NomeFileLoc & Chr$(34), 1, 0
    ElseIf tipoEsp = 1 Then 'esporta in dbmeeting
        DoCmd.SetWarnings False
        'CurrentDb.Execute "delete * from classificaSocietaPuntiBase"
        'DoCmd.OpenQuery "cmdEsportaClSocietaInDbMeeting"
        'MsgBox "Attenzione!!! La Classifica Società è stata depositata in tabella temporanea", vbInformation + vbOKOnly
        DoCmd.OpenQuery "cmdEsportaClSocietaInDbMeeting"
        MsgBox "Attenzione!!! La Classifica Società è stata depositata in tabella temporanea", vbInformation + vbOKOnly
    End If
exit_EsportaTempiRecord:
    On Error Resume Next
    Exit Function
err_EsportaProgrammaInExcel_fileAperto:
    MsgBox "ATTENZIONE!!!" & vbCrLf & vbCrLf & "Probabilmente il file di excel risulta già aperto" _
    & vbCrLf & "CHIUDERE IL FILE PRIMA DELLA NUOVA ESPORTAZIONE", vbInformation + vbOKOnly, "File Aperto"
End Function
Function AssegnazioneCorsia()
    DoCmd.OpenForm "AssegnazioneCorsie", acFormDS
End Function
Function ClassificaStagionaleSocietàFiltroNumProve()
    Dim db As Object
    Dim qdfClassifica As Object
    Dim rcsClassifica As Object
    Dim k As Integer
    Dim i As Integer
    Dim x As Integer
    Dim Temp As Long
    Dim tempfascia As Integer
    Dim risposta As Integer

    DoCmd.SetWarnings False
    CurrentDb.Execute "DELETE * FROM ClassificaStagionale"
    CurrentDb.Execute "DELETE * FROM ClStagionaleSocietàSel"
    Set db = CurrentDb()
    Set qdfClassifica = db.QueryDefs("QCmdClassificaStagionaleFiltro")
    qdfClassifica.Parameters("CampionatoImp") = Forms!ClassificaStagionale!TipoCampionato
    For k = 1 To Forms!ClassificaStagionale!ProveValide
        CurrentDb.Execute "DELETE * FROM ClassificaStagionaleFiltro"
        qdfClassifica.Execute
        DoCmd.OpenQuery ("QCmdClStagionaleSel")
    Next k
    Forms!inizio!Parametro1 = UltimaDataStagione 'Forms!ClassificaStagionale!UltimaData
    Call AggFasceUisp
    DoCmd.OpenQuery ("QCmdClassificaStagionale")
    Set rcsClassifica = db.OpenRecordset("ClassificaStagionale")
    If Not rcsClassifica.EOF Then
        Do Until rcsClassifica.EOF
            i = 0
            tempfascia = rcsClassifica!IdFascia
            Do While rcsClassifica!IdFascia = tempfascia
                i = i + 1
                'If RcsClassifica!Punteggio < Temp Then
                    x = i
                    Temp = rcsClassifica!Punteggio
                    rcsClassifica.Edit
                    rcsClassifica!Piazzamento = i
                    rcsClassifica.Update
                'Else
                    'RcsClassifica.Edit
                    'RcsClassifica!Piazzamento = X
                    'RcsClassifica.Update
                'End If
                rcsClassifica.MoveNext
                If rcsClassifica.EOF Then
                    Exit Do
                End If
            Loop
        Loop
        rcsClassifica.Close
        qdfClassifica.Close
        Dim DocName As String
        DocName = "ClassificaStagionale"
        DoCmd.OpenReport DocName, A_PREVIEW
    Else
        Beep
        risposta = MsgBox("Attenzione classifica stagionale non stampabile.@Premere 'OK' per proseguire.", vbOKOnly, "Classifca non stampabile")
    End If
    DoCmd.SetWarnings True
End Function
Function azzeraCronoCorsia()
    Dim risposta As String
    Dim TurnoRif
    DoCmd.SetWarnings False

    TurnoRif = CInt(InputBox("INSERIRE IL TURNO DI RIFERIMENTO DA CUI PARTIRE PER IL RESET", "Turno di riferimento", 1))
    If TurnoRif <> "" Then
        If VarType(TurnoRif) = vbInteger And TurnoRif <= DMax("Turno", "LocalitàTurni", "IdLocalità = " & Forms!ImpostaLocalitàMeeting!CercaLocalità) Then
            Forms!inizio!Parametro1 = TurnoRif
            DoCmd.OpenQuery "cmdAzzeraCronoCorsia"
            DoCmd.OpenQuery "cmdAzzeraCronoCorsiaStaffette"
        Else
            MsgBox "Turno inserito non valido", vbExclamation + vbOKOnly, "Input non valido"
        End If
    End If
End Function
Function ClassificaAssolutaPuntiStaffette(ByRef Id As Long)
    Dim db As Object
    Dim RisultatiQ As Object
    Dim Risultati As Object
    Dim QdfPunteggi As Object
    Dim Temp As Single
    Dim i As Integer
    Dim x As Integer
    Dim Ristampa As Boolean
    Dim DocName As String
    Dim risposta As Integer
    Dim Sesso As String
    Dim SessoTemp As String
    Dim Messaggio As String

    Set db = CurrentDb()
    DoCmd.SetWarnings False

    Set RisultatiQ = db.QueryDefs("QStaffetteAssolutaPunti")
    RisultatiQ.Parameters("GaraImp") = Id
    Set Risultati = RisultatiQ.OpenRecordset()
    Do Until Risultati.EOF
        SessoTemp = Risultati!Sesso
        i = 1
        Temp = 10000
        Do While Risultati!Sesso = SessoTemp
            If Risultati!PuntiTab < Temp Then
                x = i
                Risultati.Edit
                Risultati!PiazzAss = x
                Risultati.Update
                Temp = Risultati!PuntiTab
            Else
                Risultati.Edit
                Risultati!PiazzAss = x
                Risultati.Update
            End If
            i = i + 1
            Risultati.MoveNext
            If Risultati.EOF Then
                Exit Do
            End If
        Loop
    Loop
    RisultatiQ.Close
    Risultati.Close
    DoCmd.Echo True
End Function
Function ClassificaAssolutaStaffette(ByRef Id As Long)
    Dim db As Object
    Dim RisultatiQ As Object
    Dim Risultati As Object
    Dim QdfPunteggi As Object
    Dim Temp As Single
    Dim i As Integer
    Dim x As Integer
    Dim Ristampa As Boolean
    Dim DocName As String
    Dim risposta As Integer
    Dim Sesso As String
    Dim SessoTemp As String
    Dim Messaggio As String

    Set db = CurrentDb()
    DoCmd.SetWarnings False

    Set RisultatiQ = db.QueryDefs("QStaffetteAssoluta")
    RisultatiQ.Parameters("GaraImp") = Id
    Set Risultati = RisultatiQ.OpenRecordset()
    Do Until Risultati.EOF
        SessoTemp = Risultati!Sesso
        i = 1
        Temp = 0
       Do While Risultati!Sesso = SessoTemp
            If Risultati!TempoGara > Temp Then
                x = i
                Risultati.Edit
                Risultati!PiazzAss = x
                Risultati.Update
                Temp = Risultati!TempoGara
            Else
                Risultati.Edit
                Risultati!PiazzAss = x
                Risultati.Update
            End If
            i = i + 1
            Risultati.MoveNext
            If Risultati.EOF Then
                Exit Do
            End If
        Loop
    Loop
    RisultatiQ.Close
    Risultati.Close
    DoCmd.Echo True
End Function
