Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database
Option Explicit
Dim fb As OPENFILENAME
Function ImportaIscrizioniOnline(NomeFile As String, TipoImpOnline As Integer)
 On Error GoTo err_ImportaIscrizioniOnline
    Dim NomeSpecifica As String
    Dim nomeTabella As String
    Dim risposta As Integer
    Dim fs As Object
    Dim Tipo As Integer

    Tipo = 1 '1 file iscrizioni completo - 2 file iscrizioni crono - 3 file csv risultati
    ImportaIscrizioniOnline = True
    CurrentDb.Execute "Delete * from ImportOnLineNew"
    risposta = ImportaIscrizioniOnLineCreaFile(NomeFile, Tipo)
    If risposta = True Then
        nomeTabella = "ImportOnlineNew"
        If Tipo = 1 Then
            NomeSpecifica = "ImportOnLineFinNew"
            DoCmd.TransferText acImportDelim, NomeSpecifica, nomeTabella, NomeFile
            'DoCmd.OpenQuery "cmdImportaIscrizioniOnLineFinCambiaAccento" tolto con nuovo portale con esportazione caratteri utf-8
            DoCmd.OpenQuery "cmdImportOnlineFin1"   'sitemazione cognomi e nomi
            DoCmd.OpenQuery "cmdImportOnlineFin2"   'sistemazione date di nascita
            DoCmd.OpenQuery "cmdImportOnlineFin2_1" 'sistemazione codici atleta staffetta non valorizzati e sesso uguale a sessogara
            DoCmd.OpenQuery "cmdImportOnlineFin3"   'Accodamento nuove società
            DoCmd.OpenQuery "cmdImportOnlineFin3_1"   'Aggiornamento descrizione ricevuta società
            DoCmd.OpenQuery "cmdImportOnlineFin3_2"   'Aggiornamento Desc Societa e Regione
            DoCmd.OpenQuery "cmdImportOnlineFin4"   'Accodamento nuovi atleti
            DoCmd.OpenQuery "cmdImportOnlineFin4_1" 'nuovi atleti da atleta1 staff
            DoCmd.OpenQuery "cmdImportOnlineFin4_2" 'nuovi atleti da atleta2 staff
            DoCmd.OpenQuery "cmdImportOnlineFin4_3" 'nuovi atleti da atleta3 staff
            DoCmd.OpenQuery "cmdImportOnlineFin4_4" 'nuovi atleti da atleta4 staff
            DoCmd.OpenQuery "cmdImportOnlineFin5"   'Agiornamento atleti esistenti
            DoCmd.OpenQuery "cmdImportOnlineFin6"   'Accodamento iscrizioni in tabella di caricamento
            DoCmd.OpenQuery "cmdImportOnlineFin6_2" 'Aggiorno flag staffetta in tabella di caricamento
            DoCmd.OpenQuery "cmdImportOnlineFin6_3" 'Aggiorno categoria staffetta in tabella di caricamento
            DoCmd.OpenQuery "cmdImportOnlineFin7_1" 'atleti solo staffetta da atleta1 staff
            DoCmd.OpenQuery "cmdImportOnlineFin7_2" 'atleti solo staffetta da atleta2 staff
            DoCmd.OpenQuery "cmdImportOnlineFin7_3" 'atleti solo staffetta da atleta3 staff
            DoCmd.OpenQuery "cmdImportOnlineFin7_4" 'atleti solo staffetta da atleta4 staff
            CurrentDb.Execute "Delete * from ImportOnLineNew"
            Set fs = CreateObject("scripting.filesystemobject")
            If fs.FileExists(NomeFile) Then
                fs.DeleteFile (NomeFile)
            End If
        Else
            TipoImpOnline = 3
            NomeSpecifica = "ImportOnLineRisultatiNew"
'            NomeSpecifica = "ImportOnLineRisultatiCsv"
            DoCmd.TransferText acImportDelim, NomeSpecifica, nomeTabella, NomeFile
            If Forms!inizio!Comitato = "Uisp" Then
                DoCmd.OpenQuery "cmdImportaIscrizioniOnLineFinCambiaAccento"
            End If
'            DoCmd.OpenQuery "cmdImportOnline1New"
'            DoCmd.OpenQuery "cmdImportOnline2csvrisultati"
            DoCmd.OpenQuery "cmdImportOnline1new2018"
            DoCmd.OpenQuery "cmdImportOnline2csvrisultati2018"
            If Forms!inizio!Comitato = "Uisp" Then
                risposta = AggiornaSocietaDifferenti()
            End If
'            DoCmd.OpenQuery "cmdImportOnline6"
            DoCmd.OpenQuery "cmdImportOnline6_2018"
            CurrentDb.Execute "Delete * from ImportOnLineNew"
            Set fs = CreateObject("scripting.filesystemobject")
            If fs.FileExists(NomeFile) Then
                fs.DeleteFile (NomeFile)
            End If
        End If
        DoCmd.SetWarnings False
        CurrentDb.Execute "Delete * from TabCancIscrizioniOnLineEliminate"
        'DoCmd.OpenQuery "cmdAccIscrizioniOnlineEliminate"
        DoCmd.OpenQuery "cmdAccIscrizioniOnlineEliminate_senzaCodice"
        DoCmd.OpenQuery "cmdCancMeetingiscrizioniOnLine"
        CurrentDb.Execute "Delete * from TabCancIscrizioniOnLineEliminate"
        Call CancIscrizioniNulle
    End If
exit_ImportaIscrizioniOnline:
    On Error Resume Next
    CurrentDb.Execute "Delete * from ImportOnLineNew"
    Set fs = Nothing
    Exit Function
err_ImportaIscrizioniOnline:
    MsgBox Err.Description
    ImportaIscrizioniOnline = False
    Resume exit_ImportaIscrizioniOnline
End Function
Function ImportaIscrizioniOnLineCreaFile(NomeFile As String, Tipo As Integer)
On Error GoTo error_ImportaIscrizioniOnLineCreaFile
    Dim risposta As Integer
    Dim fs As Object
    Dim ftextInput As Object
    Dim ftextOutput As Object
    Dim riga As String
    Dim TipoFile As String
    Dim Controllo As Integer
    Dim TipoFileTemp As Integer
    Dim PercorsoSalvataggio As String
    Dim NomeFileOutput As String
    Dim LunghezzaPrimoCampo As Integer
    Dim arrRiga
    Dim ControlloStaffetta As String


    DoCmd.SetWarnings False
    Dim NomeSpecifica As String

    ImportaIscrizioniOnLineCreaFile = True
    Set fs = CreateObject("scripting.filesystemobject")
    If fs.FileExists(NomeFile) Then
        PercorsoSalvataggio = PercorsoDatabase & "Temp\"
        If Not fs.FolderExists(PercorsoSalvataggio) Then
            fs.CreateFolder (PercorsoSalvataggio)
        End If
        NomeFileOutput = PercorsoSalvataggio & "IscrDBSocIs.txt"
        Set ftextOutput = fs.CreateTextFile(NomeFileOutput, True)
        Set ftextInput = fs.OpenTextFile(NomeFile, ForReading)

        If Not ftextInput.AtEndOfLine Then
            riga = ftextInput.ReadLine
            Controllo = InStr(1, riga, "Tipo_Atleta")
            If Controllo > 0 Then
                Tipo = 1
            Else
                Tipo = 3
            End If
            Do Until ftextInput.AtEndOfStream
                riga = ftextInput.ReadLine
                ftextOutput.WriteLine riga
            Loop
            ftextOutput.Close
            NomeFile = NomeFileOutput
        End If
    End If
exit_ImportaIscrizioniOnLineCreaFile:
    On Error Resume Next
    ftextInput.Close
    ftextOutput.Close
    Set ftextOutput = Nothing
    Set ftextInput = Nothing
    Set fs = Nothing
    Exit Function
error_ImportaIscrizioniOnLineCreaFile:
    On Error Resume Next
    ImportaIscrizioniOnLineCreaFile = False
    fs.DeleteFile (NomeFileOutput)
    MsgBox "ATTENZIONE!!!" & vbCrLf & vbCrLf & "IMPORTAZIONE INTERROTTA, PER IL SEGUENTE MOTIVO:" & vbCrLf & _
    Err.Description, vbCritical, "Errore Importazione"
    Resume exit_ImportaIscrizioniOnLineCreaFile
End Function
Function AggiornaSocietaDifferenti()
    DoCmd.SetWarnings False
    CurrentDb.Execute "UPDATE ImportOnlineNew INNER JOIN Società ON ImportOnlineNew.Societa = Società.Società SET ImportOnlineNew.CodiceSocieta = [Società]![CodSocietà]"
End Function

Private Function ImportaOnline()
On Error GoTo Err_ImportaOnline
    Dim fs As Object
    Dim f As Object
    Dim rcsImport As Object
    Dim RigaFile As String
    Dim TestoMessaggio As String
    Dim i As Integer
    Dim TestGara As String
    Dim Atleta As String

    Set fs = CreateObject("scripting.FileSystemObject")
    Set f = fs.OpenTextFile(NomeFile, ForReading)
    On Error GoTo Err_NonConforme
    For i = 1 To 12
        RigaFile = f.ReadLine
    Next i
    RigaFile = ""
    On Error GoTo Err_ImportaOnline
    If Not f.AtEndOfStream Then
        Set rcsImport = CreateObject("ADODB.Recordset")
        rcsImport.Open "ImportaIscrizioni", CurrentProject.Connection, adOpenForwardOnly, adLockOptimistic
        Do Until f.AtEndOfStream
            RigaFile = f.ReadLine
            If Left(RigaFile, 7) = "trailer" Then
                Exit Do
            End If
            rcsImport.AddNew
            If Left$(RigaFile, 1) = "?" Then
                rcsImport!CodiceAtleta = ""
            Else
                rcsImport!CodiceAtleta = Trim(Left$(RigaFile, 9))
            End If
            Atleta = Trim(Mid$(RigaFile, 11, 35))
            Atleta = delSpazi(Atleta)
            rcsImport!Atleta = Replace(Atleta, "`", "'")
            rcsImport!anno = Mid(RigaFile, 47, 4)
            rcsImport!Sesso = Mid$(RigaFile, 52, 1)
            rcsImport!CodSocietà = Mid$(RigaFile, 58, 9)
            rcsImport!Società = Mid$(RigaFile, 68, 35)
            TestGara = Trim$(Mid$(RigaFile, 103, 7))
            If Right$(TestGara, 2) = "MI" Then
                TestGara = Replace(TestGara, "MI", "MX")
            End If
            rcsImport!Gara = Trim(TestGara)
            rcsImport!Min = Mid(RigaFile, 111, 2)
            rcsImport!Sec = Mid(RigaFile, 114, 2)
            rcsImport!Cent = CInt(Mid(RigaFile, 117, 1)) * 10
            rcsImport!IdLocalità = Forms!ImpostaLocalitàMeeting!CercaLocalità
            If Left$(RigaFile, 1) <> "?" Then
                rcsImport!CodiceRegione = Format(Trim(Left$(RigaFile, 3)), ">")
            Else
                rcsImport!CodiceRegione = Mid$(RigaFile, 58, 3)
            End If
            rcsImport.Update
        Loop
        rcsImport.Close
        ImportaOnline = -1
        DoCmd.SetWarnings False
        CurrentDb.Execute "Delete * from TabCancIscrizioniOnLineEliminate"
        DoCmd.OpenQuery "cmdAccIscrizioniOnlineEliminate"
        DoCmd.OpenQuery "cmdAccIscrizioniOnlineEliminate_senzaCodice"
        DoCmd.OpenQuery "cmdCancMeetingiscrizioniOnLine"
        CurrentDb.Execute "Delete * from TabCancIscrizioniOnLineEliminate"
        Call CancIscrizioniNulle
    Else
        ImportaOnline = False
        TestoMessaggio = "ATTENZIONE!!!" & vbCrLf & vbCrLf & _
        "E' STATO SELEZIONATO UN FILE VUOTO"
        MsgBox TestoMessaggio, vbInformation + vbOKOnly, "File vuoto"
        Me.btnFile.SetFocus
        Exit Function
    End If
Exit_ImportaOnline:
    On Error Resume Next
    rcsImport.Close
    Set rcsImport = Nothing
    Set fs = Nothing
    Err = 0
    Exit Function
Err_NonConforme:
    ImportaOnline = False
    TestoMessaggio = "ATTENZIONE!!!" & vbCrLf & vbCrLf & _
    "E' STATO SELEZIONATO UN FILE DI IMPORTAZIONE NON COMPATIBILE"
    MsgBox TestoMessaggio, vbInformation + vbOKOnly, "File non Compatibile"
    Me.btnFile.SetFocus
    Resume Exit_ImportaOnline
Err_ImportaOnline:
    ImportaOnline = False
    TestoMessaggio = "ATTENZIONE!!!" & vbCrLf & vbCrLf & "La procedura di verifica di " & _
    "importazione da ISCRIZIONI ONLINE è terminata con il seguente errore:" & _
    vbCrLf & vbCrLf & Err.Description
    MsgBox TestoMessaggio, vbCritical, "Errore nella funzione di verifica importazione"
    Resume Exit_ImportaOnline
End Function
Private Function ImportaOnlineStaffette()
On Error GoTo Err_ImportaOnline
    Dim fs As Object
    Dim f As Object
    Dim rcsImport As Object
    Dim RigaFile As String
    Dim TestoMessaggio As String
    Dim i As Integer
    Dim TestGara As String
    Dim Atleta As String
    Dim RigaImport As Variant
    Dim Gara As String
    Dim LunghezzaGara As Integer
    Dim LunghezzaDistanza As Integer
    Dim Stile As String
    Dim Distanza As Integer
    Dim Cat As Integer
    Dim Min As Integer
    Dim Sec As Integer
    Dim Cent As Integer
    Dim Sesso As String

    Set fs = CreateObject("scripting.FileSystemObject")
    Set f = fs.OpenTextFile(NomeFile, ForReading)
    On Error GoTo Err_NonConforme
    For i = 1 To 9
        RigaFile = f.ReadLine
    Next i
    RigaFile = ""
    On Error GoTo Err_ImportaOnline
    If Not f.AtEndOfStream Then
        Set rcsImport = CreateObject("ADODB.Recordset")
        rcsImport.Open "ImportaIscrizioni", CurrentProject.Connection, adOpenForwardOnly, adLockOptimistic
        Do Until f.AtEndOfStream
            RigaFile = f.ReadLine
            If Left(RigaFile, 7) = "trailer" Then
                Exit Do
            End If
            RigaFile = AggAccentoStringa(RigaFile)
            RigaImport = Split(RigaFile, ";")
            Gara = RigaImport(2)
            LunghezzaGara = Len(Gara)
            Distanza = Mid(Gara, 2, LunghezzaGara - 3)
            Stile = Right(Gara, 2)
            If Stile = "MI" Then Stile = "MX"
            Cat = RigaImport(4)
            If Cat = 100 Then
                Cat = 119
            Else
                Cat = Cat + 39
            End If
            Sesso = RigaImport(3)
            If Sesso = "X" Then Sesso = "Z"
            Min = Left(RigaImport(5), 2)
            Sec = Mid(RigaImport(5), 4, 2)
            Cent = Right(RigaImport(5), 2)
            rcsImport.AddNew
            rcsImport!CodSocietà = RigaImport(0)
            rcsImport!Società = delSpazi(CStr(RigaImport(1)))
            rcsImport!Atleta = delSpazi(CStr(RigaImport(1)))
            rcsImport!Gara = "4X" & Distanza & Stile
            rcsImport!Categoria = Cat
            rcsImport!Sesso = Sesso
            rcsImport!Min = Min
            rcsImport!Sec = Sec
            rcsImport!Cent = Cent
            rcsImport!CodiceAtleta1 = StrConv(RigaImport(6), vbUpperCase)
            rcsImport!Cognome1 = StrConv(Left(RigaImport(7), InStr(RigaImport(7), "  ") - 1), vbUpperCase)
            rcsImport!Nome1 = StrConv(Mid$(RigaImport(7), InStrRev(RigaImport(7), "  ") + 2), vbUpperCase)
            rcsImport!Atleta1 = StrConv(Left(RigaImport(7), InStr(RigaImport(7), "  ") - 1) & " " & Mid$(RigaImport(7), InStrRev(RigaImport(7), "  ") + 2), vbProperCase)
            rcsImport!Sesso1 = StrConv(RigaImport(8), vbUpperCase)
            rcsImport!Anno1 = RigaImport(9)
            rcsImport!CodiceAtleta2 = StrConv(RigaImport(10), vbUpperCase)
            rcsImport!Cognome2 = StrConv(Left(RigaImport(11), InStr(RigaImport(11), "  ") - 1), vbUpperCase)
            rcsImport!Nome2 = StrConv(Mid$(RigaImport(11), InStrRev(RigaImport(11), "  ") + 2), vbUpperCase)
            rcsImport!Atleta2 = StrConv(Left(RigaImport(11), InStr(RigaImport(11), "  ") - 1) & " " & Mid$(RigaImport(11), InStrRev(RigaImport(11), "  ") + 2), vbProperCase)
            rcsImport!Sesso2 = StrConv(RigaImport(12), vbUpperCase)
            rcsImport!Anno2 = RigaImport(13)
            rcsImport!CodiceAtleta3 = StrConv(RigaImport(14), vbUpperCase)
            rcsImport!Cognome3 = StrConv(Left(RigaImport(15), InStr(RigaImport(15), "  ") - 1), vbUpperCase)
            rcsImport!Nome3 = StrConv(Mid$(RigaImport(15), InStrRev(RigaImport(15), "  ") + 2), vbUpperCase)
            rcsImport!Atleta3 = StrConv(Left(RigaImport(15), InStr(RigaImport(15), "  ") - 1) & " " & Mid$(RigaImport(15), InStrRev(RigaImport(15), "  ") + 2), vbProperCase)
            rcsImport!Sesso3 = StrConv(RigaImport(16), vbUpperCase)
            rcsImport!Anno3 = RigaImport(17)
            rcsImport!CodiceAtleta4 = StrConv(RigaImport(18), vbUpperCase)
            rcsImport!Cognome4 = StrConv(Left(RigaImport(19), InStr(RigaImport(19), "  ") - 1), vbUpperCase)
            rcsImport!Nome4 = StrConv(Mid$(RigaImport(19), InStrRev(RigaImport(19), "  ") + 2), vbUpperCase)
            rcsImport!Atleta4 = StrConv(Left(RigaImport(19), InStr(RigaImport(19), "  ") - 1) & " " & Mid$(RigaImport(19), InStrRev(RigaImport(19), "  ") + 2), vbProperCase)
            rcsImport!Sesso4 = StrConv(RigaImport(20), vbUpperCase)
            rcsImport!Anno4 = RigaImport(21)
            rcsImport!Staffetta = -1
            rcsImport!OnLine = -1
            rcsImport!IdLocalità = Forms!ImpostaLocalitàMeeting!CercaLocalità
            rcsImport.Update
        Loop
        rcsImport.Close
        ImportaOnlineStaffette = -1
    Else
        ImportaOnline = False
        TestoMessaggio = "ATTENZIONE!!!" & vbCrLf & vbCrLf & _
        "E' STATO SELEZIONATO UN FILE VUOTO"
        MsgBox TestoMessaggio, vbInformation + vbOKOnly, "File vuoto"
        Me.btnFile.SetFocus
        Exit Function
    End If
Exit_ImportaOnline:
    On Error Resume Next
    rcsImport.Close
    Set rcsImport = Nothing
    Set fs = Nothing
    Err = 0
    Exit Function
Err_NonConforme:
    ImportaOnline = False
    TestoMessaggio = "ATTENZIONE!!!" & vbCrLf & vbCrLf & _
    "E' STATO SELEZIONATO UN FILE DI IMPORTAZIONE NON COMPATIBILE"
    MsgBox TestoMessaggio, vbInformation + vbOKOnly, "File non Compatibile"
    Me.btnFile.SetFocus
    Resume Exit_ImportaOnline
Err_ImportaOnline:
    ImportaOnline = False
    TestoMessaggio = "ATTENZIONE!!!" & vbCrLf & vbCrLf & "La procedura di verifica di " & _
    "importazione da ISCRIZIONI ONLINE è terminata con il seguente errore:" & _
    vbCrLf & vbCrLf & Err.Description
    MsgBox TestoMessaggio, vbCritical, "Errore nella funzione di verifica importazione"
    Resume Exit_ImportaOnline
End Function
Function VerificaErrori()
    Dim rcsScarti As Object
    Set rcsScarti = CreateObject("ADODB.Recordset")   ' late binding (era: As New ADODB.Recordset)
    Dim NomeFileScarti As String
    Dim PercorsoSalvataggio As String
    Dim risposta As Integer
    Dim PrimoScartoStaffetta As Integer

    rcsScarti.Open "Errori_Impiscrizioni", CurrentProject.Connection, adOpenStatic
    If Not rcsScarti.EOF Then
        NomeFileScarti = "ScartiImportazione.txt"
        PercorsoSalvataggio = PercorsoDatabase & "AppoggioFile\"
        If Dir(PercorsoSalvataggio, vbDirectory) = "" Then
            MkDir (PercorsoSalvataggio)
        End If
        NomeFileScarti = PercorsoSalvataggio & NomeFileScarti
        On Error Resume Next
        Kill NomeFileScarti
        Open NomeFileScarti For Output As #1
        Print #1, "ELENCO DEI RECORD SCARTATI DURANTE L'IMPORTAZIONE DELLE ISCRIZIONI"
        Print #1, Forms!Località!Località & " --- " & Forms!Località!DataManifestazione & " --- " & Me.CodSocietà.Column(1)
        Print #1, ""
        Print #1, ""
        Print #1, "Gli scarti sono causati da:"
        Print #1, ""
        Print #1, " - Atleti doppi in archivio (Atleta - sesso - anno)"
        Print #1, " - Atleti inesistenti con scelta di non caricarli automaticamente"
        Print #1, " - Gare inesistenti"
        Print #1, ""
        Print #1, ""
        Print #1, "------------------------------------------------------------------"
        Print #1, "Atleta                         Sesso Anno Gara              Tempo "
        Print #1, "------------------------------------------------------------------"
        Do Until rcsScarti.EOF
            Dim AtletatXT As String
            Dim lunghezza As Integer
            Dim Differenza As Integer
            Dim recordScarti As String
            Dim TestoMessaggio As String
            Dim StringaComando As String
            Dim TempoGara As String

            If IsNull(rcsScarti!AtletiStaffetta) Then
                AtletatXT = StrConv(Left(rcsScarti!Atleta, 30), vbProperCase)
                lunghezza = Len(AtletatXT)
                If lunghezza > 30 Then
                    Differenza = 0
                Else
                    Differenza = 30 - lunghezza
                End If
                recordScarti = recordScarti & AtletatXT & String(Differenza, " ") & " "
                If Not IsNull(rcsScarti!Sesso) Then
                    recordScarti = recordScarti & rcsScarti!Sesso & "     "
                Else
                    recordScarti = recordScarti & rcsScarti!Sesso & "      "
                End If
                If Not IsNull(rcsScarti!anno) Then
                    recordScarti = recordScarti & rcsScarti!anno & " "
                Else
                    recordScarti = recordScarti & rcsScarti!anno & "     "
                End If
                lunghezza = Len(rcsScarti!Gara)
                If lunghezza > 15 Then
                    Differenza = 0
                Else
                    Differenza = 15 - lunghezza
                End If
                TempoGara = Format(rcsScarti!Min, "00") & "." & Format(rcsScarti!Sec, "00") & "." & Format(rcsScarti!Cent, "00")
                recordScarti = recordScarti & Left(rcsScarti!Gara, 15) & String(Differenza, " ") & " "
                recordScarti = recordScarti & TempoGara & " "
                Print #1, recordScarti
            Else
                If PrimoScartoStaffetta = 0 Then
                    Print #1, ""
                    Print #1, ""
                    Print #1, "------------------------------------------------------------------"
                    Print #1, "|Staffette IMPORTATE ma con Atleti Anomali                       |"
                    Print #1, "|Verifica disponibile con il report STAFFETTE CON ATLETI ANOMALI |"
                    Print #1, "------------------------------------------------------------------"
                    PrimoScartoStaffetta = 1
                End If
                Print #1, ""
                Print #1, rcsScarti!AtletiStaffetta
                Print #1, "------------------------------------------------------------------"
            End If
            recordScarti = ""
            rcsScarti.MoveNext
        Loop
        Close #1
        rcsScarti.Close
        Set rcsScarti = Nothing
        TestoMessaggio = "L'IMPORTAZIONE PRESENTA DELLE ISCRIZIONI SCARTATE CONSULTABILI APRENDO IL FILE: " & NomeFileScarti
        MsgBox TestoMessaggio, vbInformation + vbOKOnly, "Avviso"
        StringaComando = "Notepad.exe " & NomeFileScarti
        risposta = Shell(StringaComando, vbNormalFocus)
    Else
        Dim fs As Object
        Set fs = CreateObject("scripting.FileSystemObject")
        NomeFileScarti = PercorsoDatabase & "AppoggioFile\ScartiColonneIscrizioni.txt"
        If fs.FileExists(NomeFileScarti) Then
            TestoMessaggio = "IMPORTAZIONE ISCRIZIONI TERMINATA CORRETTAMENTE" & vbCrLf & _
            "premendo OK saranno visualizzate le colonne scartate"
            MsgBox TestoMessaggio, vbInformation + vbOKOnly, "Avviso"
            StringaComando = "Notepad.exe " & NomeFileScarti
            risposta = Shell(StringaComando, vbNormalFocus)
        Else
            TestoMessaggio = "IMPORTAZIONE ISCRIZIONI TERMINATA CORRETTAMENTE"
            MsgBox TestoMessaggio, vbInformation + vbOKOnly, "Avviso"
        End If
    End If
End Function
Private Sub btnFile_Click()
On Error GoTo Err_btnFile_Click
    Dim risposta As Integer
    Dim estensione As String

    Select Case Me.OrigineDati
        Case 1
            estensione = "txt,csv"
        Case 2
            estensione = "xls"
        Case 3
            estensione = "txt,csv"
    End Select
    risposta = ShowFile(Me, fb, NomeFile, estensione)
    If risposta <> 0 Then
        NomeFile = Left(fb.lpstrFile, InStr(fb.lpstrFile, vbNullChar) - 1)
    Else
        NomeFile = ""
    End If
exit_btnFile_Click:
    Exit Sub

Err_btnFile_Click:
    MsgBox Err.Description
    Resume exit_btnFile_Click
End Sub

Private Sub btnUltimoCaricoUisp_Click()
    Call UispApriUltimoCarico
End Sub

Private Sub CodSocietà_AfterUpdate()
    If Not IsNull(Me.CodSocietà) And Me.CodSocietà <> "" Then
        Me.ImpostaRegione = Me.CodSocietà.Column(2)
        'If Not IsNull(DLookup("Regione", "Società", "CodSocietà = '" & CodSocietà & "'")) Then
            'ImpostaRegione = DLookup("Regione", "Società", "CodSocietà = '" & CodSocietà & "'")
        'End If
    Else
        Me.ImpostaRegione = DLookup("regione", "parametriloc")
    End If
    Me.Tipo = 1
End Sub

Private Sub CodSocietà_Enter()
    Me.CodSocietà.Requery
End Sub

Private Sub CodSocietà_NotInList(NewData As String, Response As Integer)
    DoCmd.CancelEvent
    Response = acDataErrContinue
    DoCmd.OpenForm "SceltaSocietà", acPreview, , "Società Like '*" & NewData & "*'", , acDialog, Me.Name & ";" & "CodSocietà"
On Error GoTo err_CodSocietà_NotInList
    Me.CodSocietà = Forms!SceltaSocietà!CodSocietà
    DoCmd.Close acForm, "sceltaSocietà"
    Me.NomeFile.SetFocus
exit_CodSocietà_NotInList:
    Exit Sub
err_CodSocietà_NotInList:
    MsgBox "Nessuna società corrispondente all'inserimento", vbInformation
    Me.CodSocietà = ""
    DoCmd.Close acForm, "sceltaSocietà"
    Resume exit_CodSocietà_NotInList
End Sub
Private Sub Esci_Click()
    DoCmd.Close
End Sub

Private Sub Form_Activate()
    LocalitàTxt = Forms!ImpostaLocalitàMeeting!CercaLocalità.Column(1)
    If IsNull(NomeFile) Or Trim(NomeFile) = "" Then
        NomeFile = PercorsoDatabase & "Iscrizioni.xls"
    End If
    If Not IsNull(CodSocietà) Then
        Me.ImpostaRegione = Me.CodSocietà.Column(2)
        'ImpostaRegione = DLookup("Regione", "Società", "CodSocietà = '" & CodSocietà & "'")
    End If
    Me.OrigineDati.SetFocus
End Sub

Private Sub Form_Close()
    Call ChiudiMaschera(Me.OpenArgs, Me.Name)
End Sub
Private Sub ImportaDati_Click()
On Error GoTo Err_ImportaDati_Click
    Dim risposta As Integer
    Dim errori As String
    Dim NomeFileInserito As String
    Dim NomeFileIscrizioni As String
    Dim NomeFileModello As String

    If Len(Trim$(Nz(Me!NomeFile, ""))) = 0 Then
        Beep
        MsgBox "Attenzione!!!" & vbCrLf & "Per importare i dati è necessario inserire il percorso del file dati.", vbCritical, "Inserire Società"
        Exit Sub
    End If

    If Nz(Me!OrigineDati, 0) = 3 Then
        Select Case UCase$(Trim$(Nz(Forms!inizio!Comitato, "")))
            Case "FIN"
                If IscrizioniFinCsv(CStr(Me!NomeFile)) Then
                    ImportaCsvIscrizioniFin CStr(Me!NomeFile), _
                        CLng(Nz(Forms!ImpostaLocalitàMeeting!CercaLocalità, 0)), _
                        Val(Nz(Me!Turno, "")), CLng(Nz(Me!Tipo, 1))
                    Exit Sub
                End If
            Case "UISP"
                If IscrizioniUispNuovoCsv(CStr(Me!NomeFile)) Then
                    ImportaCsvIscrizioniUisp CStr(Me!NomeFile), _
                        CLng(Nz(Forms!ImpostaLocalitàMeeting!CercaLocalità, 0)), _
                        Val(Nz(Me!Turno, "")), CLng(Nz(Me!Tipo, 1))
                    Exit Sub
                End If
        End Select
    End If

    Dim ImportazioneOK As String
    Dim ImportazioneConErrori As String
    Dim NuoviAtleti As Integer
    Dim RcsNuoveIscrizioni As Object
    Set RcsNuoveIscrizioni = CreateObject("ADODB.Recordset")   ' late binding (era: As New ADODB.Recordset)
    Dim rcsNuoveStaffette As Object
    Dim rcsLocalità As Object
    Set rcsLocalità = CreateObject("ADODB.Recordset")   ' late binding (era: As New ADODB.Recordset)
    Dim SqlTxt1 As String
    Dim SqlTxt2 As String
    Dim SqlTxt3 As String
    Dim sqlTxt As String
    Dim PrefissoCodice As String
    Dim IdProvvisorio As String
    Dim rcsErrori As Object
    Dim TipoImpOnline As Integer

    SqlTxt1 = "SELECT MeetingIscrizioni.Registrazione, MeetingIscrizioni.OnLine"
    SqlTxt1 = SqlTxt1 & " FROM MeetingIscrizioni"
    SqlTxt1 = SqlTxt1 & " WHERE MeetingIscrizioni.IdLocalità= " & Forms!ImpostaLocalitàMeeting!CercaLocalità & " AND MeetingIscrizioni.Registrazione = 0;"
    SqlTxt2 = "SELECT Località.ProgressivoGare, Località.ProgressivoStaffette"
    SqlTxt2 = SqlTxt2 & " FROM Località"
    SqlTxt2 = SqlTxt2 & " WHERE Località.IdLocalità = " & Forms!ImpostaLocalitàMeeting!CercaLocalità & ";"
    SqlTxt3 = "SELECT Staffette.Registrazione"
    SqlTxt3 = SqlTxt3 & " FROM GareLocalità INNER JOIN Staffette ON GareLocalità.IdgaraLocalità = Staffette.IdGaraLocalità"
    SqlTxt3 = SqlTxt3 & " WHERE GareLocalità.IdLocalità = " & Forms!ImpostaLocalitàMeeting!CercaLocalità & " AND Staffette.Registrazione = 0;"

    If DCount("Id", "IdGaraLocalità", "IdLocalità = " & Forms!ImpostaLocalitàMeeting!CercaLocalità) > 0 And IsNull(Turno) Then
        Beep
        risposta = MsgBox("ATTENZIONE!!!" & vbCrLf & "Risultano caricati piu turni gara con gare uguali. Valorizzare il campo 'Turno' per  una corretta importazione dei dati." & vbCrLf & vbCrLf & "Premere OK per continuare con l'importazione (possibili gare doppie) o CANCEL per effettuare l'inserimento del Turno gara", vbCritical + vbOKCancel + vbDefaultButton2, "Inserire Turno")
        If risposta = vbCancel Then
            Exit Sub
        End If
    End If
    IdProvvisorio = "X"

    rcsLocalità.Open SqlTxt2, CurrentProject.Connection, adOpenKeyset, adLockOptimistic

    ImportazioneConErrori = "Si sono verificati degli errori nell'importazione!!." & vbCr & vbLf & "Consultare gli appositi report per il dettaglio degli errori." & vbCr & vbLf & "Premere 'OK' per proseguire"
    ImportazioneOK = "Importazione terminata correttamente." & vbCr & vbLf & "Premere 'OK' per proseguire"

    DoCmd.Hourglass True
    DoCmd.SetWarnings False
    CurrentDb.Execute "Delete * from ImportaIscrizioni"
    CurrentDb.Execute "Delete * from IscrittiAtletiTemp"
    CurrentDb.Execute "Delete * from Errori_Impiscrizioni"
    DoCmd.OpenQuery "cmdCancAtletiDoppi_SocietaFittizia"

On Error Resume Next
    Dim NomeFileScarti As String
    Dim PercorsoSalvataggio As String
    DoCmd.DeleteObject acTable, "ImportIscrizioniXls"
    NomeFileScarti = "ScartiColonneIscrizioni.txt"
    PercorsoSalvataggio = PercorsoDatabase & "AppoggioFile\"
    NomeFileScarti = PercorsoSalvataggio & NomeFileScarti
    Kill NomeFileScarti
On Error GoTo Err_ImportaDati_Click
    Select Case Me.OrigineDati
        Case 2
            If IsNull(CodSocietà) Then
                Beep
                risposta = MsgBox("ATTENZIONE!!!" & vbCrLf & "Non è stato valorizzato il campo Societa, per procedere è necessario che il file di excel contenga questa informazione." & vbCrLf & "VUOI PROSEGUIRE?", vbYesNo + vbDefaultButton2, "SOCIETA' NON INSERITA")
                If risposta = vbNo Then
                    GoTo Exit_ImportaDati_Click
                End If
            End If
            NomeFileInserito = NomeFile
            DoCmd.TransferSpreadsheet acImport, acSpreadsheetTypeExcel8, "ImportIscrizioniXls", NomeFileInserito
            risposta = ImportaIscrizionixls()
            If risposta = 2 Then
                GoTo Exit_ImportaDati_Click
            End If
            Call SeparaCognomeNome("ImportaIscrizioni")
            risposta = AggAccentoAtleti("ImportaIscrizioni")
            If Me.ImportaAgonisti Then
                DoCmd.OpenQuery ("cmdAggStaffetteImportaIscrizioni_agonisti")
            Else
                DoCmd.OpenQuery ("cmdAggStaffetteImportaIscrizioni")
            End If
            DoCmd.OpenQuery ("cmdAggMaiuscoleImportaIscrizioni")
            DoCmd.OpenQuery ("QCmdAggMin")
            DoCmd.OpenQuery ("QCmdAggSec")
            DoCmd.OpenQuery ("QCmdAggCent")
            DoCmd.OpenQuery ("QCmdAggAnno")
            'annulla codici atleta vuoti
            CurrentDb.Execute "UPDATE ImportaIscrizioni SET ImportaIscrizioni.CodiceAtleta = Null WHERE ImportaIscrizioni.CodiceAtleta = ''"
            If Forms!inizio!Comitato = "Fin" Then
                risposta = VerificaCodiceAtleta(ImpostaRegione)
            End If

            DoCmd.OpenQuery ("QcmdImpIscrittiAtletiTemp")
            'DoCmd.OpenQuery ("QcmdImpIscrittiAtletiTemp2")
            DoCmd.OpenQuery ("cmdCancCodiciIncongruenti")
            DoCmd.OpenQuery "cmdAggRegioneAtletiTemp"
            DoCmd.OpenQuery ("QCmdAggSocietàAtleti") 'da aggiornare per uisp con codice fiscale - per la fin non più in uso
            DoCmd.OpenQuery ("QCmdAggSocietàAtleti2")
            DoCmd.OpenQuery "cmdAggTipoAtletaDaImportaIscrizioni"   'ripristina tipo atleta dal file iscrizioni
            DoCmd.OpenQuery "cmdCancIscrittiCategoriaIncongruente"  'elimina iscrizioni degli atleti con categoria incongruente
            DoCmd.OpenQuery "cmdCancAtletiCategoriaIncongruente"    'elimina atleti che hanno anno di nascita incongruente con le categorie
            DoCmd.OpenQuery ("QcmdAggDataNascita1")
            DoCmd.OpenQuery ("QcmdAggDataNascita2")
            DoCmd.OpenQuery ("QCmdAggCodiceAtleta")
            DoCmd.OpenQuery ("QcmdAggCodFiscale2")
            NuoviAtleti = DCount("Atleta", "QryImpIscrittiNuoviAtleti") + DCount("Atleta", "QryImpIscrittiNuoviAtleti2") ' commento inserito in data 30/10/2005 da verificare avendo modificato la query QryImpIscrittiNuoviAtleti che verifica tutti i record anche quelli con codice definitivo + DCount("Atleta", "QryImpIscrittiNuoviAtleti2")
        Case 3
            TipoImpOnline = 1
            risposta = ImportaIscrizioniOnline(Me.NomeFile, TipoImpOnline)
            If Not risposta Then
                GoTo Exit_ImportaDati_Click
            End If
            'CurrentDb.Execute "UPDATE ImportaIscrizioni SET ImportaIscrizioni.CodiceAtleta = Null WHERE ImportaIscrizioni.CodiceAtleta = ''"
            'risposta = AggAccentoAtleti("ImportaIscrizioni")
            'DoCmd.OpenQuery ("cmdAggSpaziIscrizioniOnlineAtleta")
            'Call SeparaCognomeNome("ImportaIscrizioni")
            'DoCmd.OpenQuery ("cmdAggMaiuscoleImportaIscrizioni")
            'DoCmd.OpenQuery ("cmdAggiornaAtletiOnLine")
            'DoCmd.OpenQuery ("cmdAggiornaAtletiOnLine2")
            'DoCmd.OpenQuery "cmdSocietOnLineNew"
            DoCmd.OpenQuery ("QCmdImpIscrittiAtletiTempOnLine")
            'DoCmd.OpenQuery ("QcmdImpIscrittiAtletiTemp2")
            'DoCmd.OpenQuery ("cmdCancCodiciIncongruentiOnLine")
            'DoCmd.OpenQuery ("cmdAggCodiceRegione")
            'DoCmd.OpenQuery "cmdAtletiOnLineNew"
            'DoCmd.OpenQuery ("QCmdAggSocietàAtleti")
            DoCmd.OpenQuery ("QCmdAggCodiceAtleta")
            'NuoviAtleti = DCount("Atleta", "QryImpIscrittiNuoviAtletiOnLineProvvisori")
        Case 4
            risposta = ImportaOnlineStaffette()
            If Not risposta Then
                GoTo Exit_ImportaDati_Click
            End If
            DoCmd.OpenQuery "cmdSocietOnLineNew"
            DoCmd.OpenQuery "cmdAtletiOnLineNewStaffette1"
            DoCmd.OpenQuery "cmdAtletiOnLineNewStaffette2"
            DoCmd.OpenQuery "cmdAtletiOnLineNewStaffette3"
            DoCmd.OpenQuery "cmdAtletiOnLineNewStaffette4"
            DoCmd.OpenQuery ("QCmdAggSocietàAtleta1ImpOnLine")
            DoCmd.OpenQuery ("QCmdAggSocietàAtleta2ImpOnLine")
            DoCmd.OpenQuery ("QCmdAggSocietàAtleta3ImpOnLine")
            DoCmd.OpenQuery ("QCmdAggSocietàAtleta4ImpOnLine")
            DoCmd.OpenQuery "cmdCancStaffetteOnLine"
            DoCmd.OpenQuery ("cmdAccodaIscrizioniStaffetteOnLine")                  'Aggiunge icrizioni staffette
            DoCmd.OpenQuery ("QcmdImpIscrizioniErroreStaffetteScartate")
            Set rcsNuoveStaffette = CreateObject("ADODB.Recordset")
            rcsNuoveStaffette.Open SqlTxt3, CurrentProject.Connection, adOpenKeyset, adLockOptimistic
            Do Until rcsNuoveStaffette.EOF
                rcsLocalità!ProgressivoStaffette = rcsLocalità!ProgressivoStaffette + 1
                rcsLocalità.Update
                rcsNuoveStaffette!Registrazione = rcsLocalità!ProgressivoStaffette
                rcsNuoveStaffette.Update
                rcsNuoveStaffette.MoveNext
            Loop
            rcsNuoveStaffette.Close
        Case 5
            If IsNull(CodSocietà) Then
                Beep
                risposta = MsgBox("ATTENZIONE!!!" & vbCrLf & "Non è stato valorizzato il campo Societa, per procedere è necessario che il file di excel contenga questa informazione." & vbCrLf & "VUOI PROSEGUIRE?", vbYesNo + vbDefaultButton2, "SOCIETA' NON INSERITA")
                If risposta = vbNo Then
                    GoTo Exit_ImportaDati_Click
                End If
            End If
            NomeFileInserito = NomeFile
            DoCmd.TransferSpreadsheet acImport, acSpreadsheetTypeExcel8, "ImportIscrizioniXls", NomeFileInserito
            risposta = DeleteImportErrors()
            risposta = ImportaIscrizioniStaffetteXls()
            If risposta = 2 Then
                GoTo Exit_ImportaDati_Click
            End If
            DoCmd.OpenQuery "QcmdImpIscrittiNuoviAtletiStaffette1"
            DoCmd.OpenQuery "QcmdImpIscrittiNuoviAtletiStaffette2"
            DoCmd.OpenQuery "QcmdImpIscrittiNuoviAtletiStaffette3"
            DoCmd.OpenQuery "QcmdImpIscrittiNuoviAtletiStaffette4"
            Call correggiCognomeNullo
            DoCmd.OpenQuery "cmdAggSenzaCodice"
            'DoCmd.OpenQuery "cmdAtleta1SessoStaffette" 'aggiorna sesso per atleti senza sesso valorizzato ma già presenti in archivio atleti
            'DoCmd.OpenQuery "cmdAtleta2SessoStaffette"
            'DoCmd.OpenQuery "cmdAtleta3SessoStaffette"
            'DoCmd.OpenQuery "cmdAtleta4SessoStaffette"
            DoCmd.OpenQuery "cmdAtletiStaffette1"
            DoCmd.OpenQuery "cmdAtletiStaffette2"
            DoCmd.OpenQuery "cmdAtletiStaffette3"
            DoCmd.OpenQuery "cmdAtletiStaffette4"
    End Select
    'If Me.OrigineDati <> 3 Or Forms!Inizio!Comitato = "Uisp" Then
    If NuoviAtleti > 0 Then
    CurrentDb.Execute "DELETE MeetingAtleti.*, MeetingAtleti.CodiceAtleta, MeetingAtleti.CodSocietà FROM MeetingAtleti WHERE MeetingAtleti.CodiceAtleta Like ""y*"" OR MeetingAtleti.CodSocietà Is Null"
        Beep
        risposta = MsgBox("Attenzione!!! ci sono " & NuoviAtleti & " non presenti nell'archivio locale." & vbCr & vbLf & "Vuoi effetuare i nuovi inserimenti senza prima verificare la correttezza delle anagrafiche? (vedi apposito report)", vbInformation + vbYesNo, "Atleti non presenti in archivio")
        If risposta = vbYes Then
            DoCmd.OpenQuery ("QcmdImpIscrittiNuoviAtleti")                   'Inserisce Atleti che non sono presenti in archivio confrontando: nome Atleta, Sesso, Anno di nascita, Società di appartenenza
            DoCmd.OpenQuery ("QcmdImpIscrittiNuoviAtleti2")                   'Inserisce Atleti che non sono presenti in archivio confrontando: nome Atleta, Sesso, Anno di nascita, Società di appartenenza
            DoCmd.OpenQuery "cmdCancAtletiCategoriaIncongruente"        'elimina atleti che hanno anno di nascita incongruente con le categorie
            DoCmd.OpenQuery ("QCmdAggCodiceAtleta")
            Call AggiornaSenzaCodice(IdProvvisorio)
        End If
    End If
    'DoCmd.OpenQuery ("QCmdAggCodiciIscrittiAtletiTemp")verificare
    'DoCmd.OpenQuery ("QCmdAggCodiceImpIscrizioni") verificare
    If Me.Tipo = 2 Then
        If Me.OrigineDati = 3 Then
            DoCmd.OpenQuery ("cmdAccodaCodiciAtletiTempOnLine")
            DoCmd.OpenQuery ("cmdImportOnlineCancIscrizioniEsistenti")
            DoCmd.OpenQuery ("QcmdImpIscrittiOnLineAgg")
        Else
            DoCmd.OpenQuery ("cmdAccodaCodiciAtletiTemp")
            DoCmd.OpenQuery ("cmdCancGiaIscritti")
        End If
        CurrentDb.Execute "delete * from CodiciAtletiTemp"
        If Me.OrigineDati = 3 Then
            DoCmd.OpenQuery ("cmdCancStaffetteOnLine")
        Else
            DoCmd.OpenQuery ("cmdAccodaRegistrazioniStaffetteTemp")
            DoCmd.OpenQuery ("cmdCancStaffetteIscritte")
            CurrentDb.Execute "delete * from RegistrazioniStaffetteTemp"
        End If
    End If
    If Me.Tipo = 3 Then
        If Me.OrigineDati = 3 Then
            DoCmd.OpenQuery ("cmdImportOnlineCancIscrizioni")
            DoCmd.OpenQuery ("cmdCancStaffetteOnLine")
        Else
            DoCmd.OpenQuery ("cmdCancIscrittiPerSocietà")
            DoCmd.OpenQuery ("cmdCancStaffettePerSocietà")
        End If
    End If
    If Me.OrigineDati = 3 Or Me.OrigineDati = 5 Then
        DoCmd.OpenQuery ("cmdAccodaIscrizioniStaffetteOnLine")
    End If
    If Me.OrigineDati = 2 Then
        DoCmd.OpenQuery ("cmdAccodaIscrizioniStaffette")                  'Aggiunge icrizioni staffette
    End If
    If Me.OrigineDati = 3 Then
        DoCmd.OpenQuery ("QcmdImpIscrittiOnLine")
        DoCmd.OpenQuery ("QCmdAccodaImpIscrizioniOnLine")
    Else
        DoCmd.OpenQuery ("QcmdImpIscritti")                              'Aggiunge i nuovi atleti o gli Atleti con codice non corrispondente nella tabella MeetingIscritti
        DoCmd.OpenQuery ("QCmdAccodaImpIscrizioni")
    End If
    DoCmd.OpenQuery ("QcmdAggIscrizioniConCategoria")
    DoCmd.OpenQuery ("QcmdAggIscrizioni")
    DoCmd.OpenQuery ("QcmdAggIscrizioniBatterieMisteConCategoria")
    DoCmd.OpenQuery ("QcmdAggIscrizioniBatterieMiste")
    DoCmd.OpenQuery ("QcmdImpIscrizioniConCategoria")                            'Aggiunge i nuovi atleti o gli Atleti con codice non corrispondente nella tabella MeetingIscrizioni
    DoCmd.OpenQuery ("QcmdImpIscrizioni")                            'Aggiunge i nuovi atleti o gli Atleti con codice non corrispondente nella tabella MeetingIscrizioni
    DoCmd.OpenQuery ("QcmdImpIscrizioniBatterieMisteConCategoria")
    DoCmd.OpenQuery ("QcmdImpIscrizioniBatterieMiste")
    DoCmd.OpenQuery ("QcmdImpIscrizioniErroreGareScartate")
    DoCmd.OpenQuery ("QcmdImpIscrizioniErroreStaffetteScartate")
    RcsNuoveIscrizioni.Open SqlTxt1, CurrentProject.Connection, adOpenKeyset, adLockOptimistic
    Do Until RcsNuoveIscrizioni.EOF
        rcsLocalità!ProgressivoGare = rcsLocalità!ProgressivoGare + 1
        rcsLocalità.Update
        RcsNuoveIscrizioni!Registrazione = rcsLocalità!ProgressivoGare
        If Me.OrigineDati = 3 Then
            RcsNuoveIscrizioni!OnLine = True
        End If
        RcsNuoveIscrizioni.Update
        RcsNuoveIscrizioni.MoveNext
    Loop
    Set rcsNuoveStaffette = CreateObject("ADODB.Recordset")
    rcsNuoveStaffette.Open SqlTxt3, CurrentProject.Connection, adOpenKeyset, adLockOptimistic
    Do Until rcsNuoveStaffette.EOF
        rcsLocalità!ProgressivoStaffette = rcsLocalità!ProgressivoStaffette + 1
        rcsLocalità.Update
        rcsNuoveStaffette!Registrazione = rcsLocalità!ProgressivoStaffette
        rcsNuoveStaffette.Update
        rcsNuoveStaffette.MoveNext
    Loop
    rcsNuoveStaffette.Close
    Call AggStaffetteRigaAtleti
    DoCmd.OpenQuery ("CmdImpIscrizioniStaffetteAnomale")
    Set RcsNuoveIscrizioni = Nothing
    Set rcsLocalità = Nothing

    Call CancIscrizioniNulle
    risposta = VerificaErrori
Exit_ImportaDati_Click:
    On Error Resume Next
    DoCmd.SetWarnings True
    DoCmd.Echo True
    DoCmd.Hourglass False
    DoCmd.DeleteObject acTable, "ImportIscrizioniXls"
    'CurrentDb.Execute "Delete * from ImportaIscrizioni"
    CurrentDb.Execute "Delete * from ImportaIscrizioni2"
    CurrentDb.Execute "Delete * from IscrittiAtletiTemp"
    FileCopy NomeFileModello, NomeFileIscrizioni
    Exit Sub
Err_ImportaDati_Click:
    DoCmd.Echo True
    DoCmd.Hourglass False
    Beep
    If Err.Number = 3078 Then
        MsgBox "File non trovato"
    Else
        MsgBox Err.Description
    End If
    Resume Exit_ImportaDati_Click
End Sub

Private Sub Turno_Enter()
    MsgBox "ATTENZIONE!!!" & vbCrLf & "Valorizzare questo campo solo nel caso di gestione gare con turni di uguale composizione", vbInformation, "Avviso di compilazione"
End Sub
