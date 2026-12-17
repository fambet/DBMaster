Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database
Option Explicit
Dim AtletaDoppio As Boolean

Private Sub Assente_AfterUpdate()
    If Me.Assente Then
        CurrentDb.Execute "UPDATE MeetingIscrizioni SET MeetingIscrizioni.GaraAssente = True WHERE MeetingIscrizioni.IdLocalità=" & Forms!ImpostaLocalitàMeeting!CercaLocalità & " AND MeetingIscrizioni.CodiceAtleta=""" & Me.CodiceAtleta & """"
    Else
        CurrentDb.Execute "UPDATE MeetingIscrizioni SET MeetingIscrizioni.GaraAssente = false WHERE MeetingIscrizioni.IdLocalità=" & Forms!ImpostaLocalitàMeeting!CercaLocalità & " AND MeetingIscrizioni.CodiceAtleta=""" & Me.CodiceAtleta & """"
    End If
    Me.GareLocalità.Requery
End Sub

Private Sub AtletatXT_AfterUpdate()
    If AtletatXT <> "" Then
        CodiceAtletaTxt = AtletatXT.Column(1)   'DLookup("CodiceAtleta", "MeetingAtleti", "Atleta = """ & AtletatXT & """")
        Me.RecordsetClone.FindFirst "[CodiceAtleta] = '" & Me![CodiceAtletaTxt] & "'"
        If Not RecordsetClone.NoMatch Then
            Me.Bookmark = RecordsetClone.Bookmark
            If DCount("CodiceAtleta", "QryMeetingIscrizioni", "Atleta = """ & AtletatXT & """") > 1 Then
                AtletaDoppio = True
                Beep
                MsgBox "Attenzione!!!" & vbCr & vbLf & "Esistono più atleti in archivio con lo stesso nome verificare di aver effettuato la giusta selezione." & vbCr & vbLf & "Premere 'OK? per proseguire", vbInformation + vbOKOnly, "Avviso scelta Atleta"
                If CodSocietà = DLookup("CodiceFittizio", "DimCodici") Then
                    SocietàTxt.TabStop = True
                End If
            Else
                If CodSocietà = DLookup("CodiceFittizio", "DimCodici") Then
                    SocietàTxt.TabStop = True
                    If Not IsNull(ImpostaSocietà) Then
                        CodSocietà = ImpostaSocietà
                        SocietàTxt = CodSocietà
                    End If
                End If
            End If
        Else
            Dim CodiceAtletaTemp
            CodiceAtletaTemp = CodiceAtletaTxt
            DoCmd.GoToRecord acActiveDataObject, , acNewRec
            Me!CodiceAtletaTxt = CodiceAtletaTemp
            Me!IdLocalità = Forms!ImpostaLocalitàMeeting!CercaLocalità
            Me!CodiceAtleta = CodiceAtletaTemp
            AtletatXT = Atleta
            SocietàTxt = CodSocietà
            DoCmd.DoMenuItem acFormBar, acRecordsMenu, acSaveRecord, , acMenuVer70
            If DCount("CodiceAtleta", "MeetingAtleti", "Atleta = """ & AtletatXT & """") > 1 Then
                AtletaDoppio = True
                Beep
                MsgBox "Attenzione!!!" & vbCr & vbLf & "Esistono più atleti in archivio con lo stesso nome verificare di aver effettuato la giusta selezione." & vbCr & vbLf & "Premere 'OK? per proseguire", vbInformation + vbOKOnly, "Avviso scelta Atleta"
                If CodSocietà = DLookup("CodiceFittizio", "DimCodici") Then
                    SocietàTxt.TabStop = True
                End If
            Else
                If CodSocietà = DLookup("CodiceFittizio", "DimCodici") Then
                    SocietàTxt.TabStop = True
                    If Not IsNull(ImpostaSocietà) Then
                        CodSocietà = ImpostaSocietà
                        SocietàTxt = CodSocietà
                    End If
                End If
            End If
        End If
    End If
End Sub

Private Sub AtletatXT_NotInList(NewData As String, Response As Integer)
    Dim InizioNome As Integer
    Dim Cognome As String
    Dim Nome As String
    Dim Test As Integer
    Dim ContaSeparazioni As Integer
    Dim UltimaPosizione As String
    Dim Atleta As String

    DoCmd.SetWarnings False
    Response = acDataErrContinue
    AtletatXT = ""
    Atleta = Trim(NewData)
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
        Nome = Mid(Atleta, UltimaPosizione + 1)
        Nome = Format(CambiaAccento(Nome), ">")
        Cognome = Left(Atleta, UltimaPosizione - 1)
        Cognome = Format(CambiaAccento(Cognome), ">")
    Else
        Cognome = Atleta
        Nome = "-"
    End If
    DoCmd.OpenForm "MeetingAtleti", , , , acFormAdd, , Me.Name
    Forms!MeetingAtleti!Cognome = Format(Cognome, ">")
    Forms!MeetingAtleti!Nome = Format(Nome, ">")
    If Not IsNull(Me.ImpostaSocietà) And Me.ImpostaSocietà <> "" Then
        Forms!MeetingAtleti!ImpostaSocietà = Me.ImpostaSocietà
    End If
    DoCmd.SetWarnings True

End Sub

Private Sub CercaFuorigara_AfterUpdate()
    If CercaFuorigara = -1 Then
        Me.Filter = "FuoriGara = -1"
        Me.FilterOn = True
    Else
        Me.FilterOn = False
    End If
    AtletatXT.SetFocus

End Sub
Private Sub CodiceAtletaTxt_AfterUpdate()
On Error GoTo Err_CodiceAtletaTxt_AfterUpdate
    If Not IsNull(CodiceAtletaTxt) And CodiceAtletaTxt <> "" Then
        Dim db As Object
        Dim TestRegione As String
        Dim Differenza As Integer
        Dim i As Integer
        Dim TestLunghezza As Integer
        Dim CodiceAtletaTemp As String

        CodiceAtletaTxt = Trim(CodiceAtletaTxt)

        If Not IsNull(DLookup("CodiceAtleta", "MeetingAtleti", "CodiceAtleta = '" & CodiceAtletaTxt & "'")) Then
            Me.RecordsetClone.FindFirst "[CodiceAtleta] = '" & Me![CodiceAtletaTxt] & "'"
            If Not RecordsetClone.NoMatch Then
                Me.Bookmark = RecordsetClone.Bookmark
            Else
                CodiceAtletaTemp = CodiceAtletaTxt
                DoCmd.GoToRecord acActiveDataObject, , acNewRec
                Me!CodiceAtletaTxt = CodiceAtletaTemp
                Me!IdLocalità = Forms!ImpostaLocalitàMeeting!CercaLocalità
                Me!CodiceAtleta = CodiceAtletaTemp
                AtletatXT = Atleta
                SocietàTxt = CodSocietà
           End If
           AtletatXT.SetFocus
        Else
            CodiceAtletaTxt = ""
            AtletatXT.SetFocus
        End If
    Else
        DoCmd.CancelEvent
    End If
Exit_CodiceAtletaTxt_AfterUpdate:
    Exit Sub
Err_CodiceAtletaTxt_AfterUpdate:
    GestisciErrore "CodiceAtletaTxt_AfterUpdate"   ' revisione: messaggio + registro + ripristino avvisi (era: MsgBox Err.Description)
    Resume Exit_CodiceAtletaTxt_AfterUpdate
End Sub

Private Sub Esci_Click()
On Error GoTo Err_Esci_Click
    DoCmd.Close
Exit_Esci_Click:
    Exit Sub
Err_Esci_Click:
    GestisciErrore "Esci_Click"   ' revisione: messaggio + registro + ripristino avvisi (era: MsgBox Err.Description)
    Resume Exit_Esci_Click
End Sub
Private Sub Cancella_Click()
On Error GoTo Err_Cancella_Click
    Dim rcs As Object
    Set rcs = CreateObject("ADODB.Recordset")   ' late binding (era: As New ADODB.Recordset)
    Dim risposta As Integer
    Dim sqlTxt As String
    sqlTxt = "SELECT MeetingIscrizioni.CodiceAtleta FROM MeetingIscrizioni " & _
    "WHERE MeetingIscrizioni.IdLocalità=" & Forms!ImpostaLocalitàMeeting!CercaLocalità & _
    " AND MeetingIscrizioni.CodiceAtleta='" & Me.CodiceAtleta & "' AND MeetingIscrizioni.EsitoGara=1"
    rcs.Open sqlTxt, CurrentProject.Connection, adOpenKeyset, adLockOptimistic
    If Not rcs.EOF Then
        risposta = MsgBox("ATTENZIONE!!!" & vbCrLf & vbCrLf & "L'ATLETA RISULTA AVER GIA' EFFETTUATO " & _
                    "ALCUNE GARE. CONFERMANDO LA CANCELLAZIONE E' NECESSARIO RIELABORARE LE CLASSIFICHE " & _
                    "DELLE GARE ALLE QUALI HA PRESO PARTE", vbExclamation + vbOKCancel + vbDefaultButton2, "CONFRMA CANCELLAZIONE")
        If risposta = vbOK Then
            DoCmd.SetWarnings False
            DoCmd.RunCommand acCmdSelectRecord
            DoCmd.RunCommand acCmdDelete
            DoCmd.SetWarnings True
        End If
    Else
        risposta = MsgBox("ATTENZIONE!!!" & vbCrLf & "CONFERMATE " & _
            "LA CANCELLAZIONE DELLE ISCRIZIONI PER L'ATLETA: " & vbCrLf & vbCrLf & Format(Me.Atleta, ">"), _
            vbExclamation + vbOKCancel + vbDefaultButton2, "CONFERMA CANCELLAZIONE")
        If risposta = vbOK Then
            DoCmd.SetWarnings False
            DoCmd.RunCommand acCmdSelectRecord
            DoCmd.RunCommand acCmdDelete
            DoCmd.SetWarnings True
        End If
    End If
    Me.CodiceAtletaTxt.SetFocus

    'DoCmd.SetWarnings False
    'DoCmd.DoMenuItem acFormBar, acEditMenu, 8, , acMenuVer70
    'DoCmd.DoMenuItem acFormBar, acEditMenu, 6, , acMenuVer70
    'DoCmd.SetWarnings True
Exit_Cancella_Click:
    Exit Sub
Err_Cancella_Click:
    GestisciErrore "Cancella_Click"   ' revisione: messaggio + registro + ripristino avvisi (era: MsgBox Err.Description)
    Resume Exit_Cancella_Click
End Sub

Private Sub Form_Activate()
    ''DoCmd.GoToRecord acActiveDataObject, , acLast
    ImpostaSocietà.Requery
    If Not Me.NewRecord And Not IsNull(CodSocietà) Then
        SocietàTxt.Requery
        SocietàTxt = CodSocietà
        AtletatXT = Atleta
        CodiceAtletaTxt = CodiceAtleta
        'ImpostaSocietà = MeetingAtletiCodSocietà
        If CodSocietà = DLookup("CodiceFittizio", "DimCodici") Then
            SocietàTxt.TabStop = True
        End If
    End If
    LocalitàTxt = Forms!ImpostaLocalitàMeeting!CercaLocalità.Column(1)
    CurrentDb.Execute "Delete * from StampaCartelliniSelGara"
    DoCmd.SetWarnings False
    DoCmd.OpenQuery ("QCmdAccodaStampaCartellini")
    DoCmd.SetWarnings True
End Sub

Private Sub Form_Close()
    DoCmd.SetWarnings False
    Call CancIscrizioniNulle
    Call ChiudiMaschera(Me.OpenArgs, Me.Name)
    DoCmd.SetWarnings False
End Sub
Private Sub Form_Current()
    SocietàTxt.TabStop = False
    AtletatXT.SetFocus
    If Not Me.NewRecord And Not IsNull(CodSocietà) Then
        SocietàTxt = CodSocietà
        AtletatXT = Atleta
        CodiceAtletaTxt = CodiceAtleta
        'ImpostaSocietà = MeetingAtletiCodSocietà
    Else
        SocietàTxt = ""
        AtletatXT = ""
        CodiceAtletaTxt = ""
    End If
End Sub
Private Sub Form_Open(Cancel As Integer)
    If NomeDatabase Like "*Fin*" Then
        CodiceAtletaTxt.TabStop = True
        'CodiceAtletaTxt.Enabled = True
        'CodiceAtletaTxt.Locked = False
    End If
End Sub
Private Sub GareLocalità_Enter()
    If Not AtletaDoppio Then
        Dim stDocName As String
        Dim stLinkCriteria As String
        stDocName = "QryMeetingGareIscrizioni"
        stLinkCriteria = "[CodiceAtleta]= '" & Forms!MeetingIscrizioni![CodiceAtleta] & "'"
        DoCmd.OpenForm stDocName, , , stLinkCriteria
    Else
        AtletaDoppio = False
        AtletatXT.SetFocus
    End If
End Sub
Private Sub ImpostaSocietà_AfterUpdate()
    If ImpostaSocietà <> "" Then
        Me.Filter = "CodSocietà = '" & ImpostaSocietà & "'"
        Me.FilterOn = True
    Else
        Me.FilterOn = False
        Me.CercaFuorigara = False
    End If
    If NomeDatabase Like "*Fin*" Then
        CodiceAtletaTxt.SetFocus
    Else
        AtletatXT.SetFocus
    End If
    AtletatXT.Requery
End Sub

Private Sub ImpostaSocietà_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo Err_ImpostaSocietà_KeyDown
    If KeyCode = vbKeyReturn Then
        AtletatXT.SetFocus
    End If
Exit_ImpostaSocietà_KeyDown:
    Exit Sub
Err_ImpostaSocietà_KeyDown:
    Resume Exit_ImpostaSocietà_KeyDown
End Sub
Private Sub ImpostaSocietà_NotInList(NewData As String, Response As Integer)
    DoCmd.CancelEvent
    Response = acDataErrContinue
    DoCmd.OpenForm "SceltaSocietà", acPreview, , "Società Like '*" & NewData & "*'", , acDialog, Me.Name & ";" & "ImpostaSocietà"
On Error GoTo err_ImpostaSocietà_NotInList
    Me.ImpostaSocietà = Forms!SceltaSocietà!CodSocietà
    DoCmd.Close acForm, "sceltaSocietà"
    Call ImpostaSocietà_AfterUpdate
exit_ImpostaSocietà_NotInList:
    Exit Sub
err_ImpostaSocietà_NotInList:
    DoCmd.Close acForm, "sceltaSocietà"
    MsgBox "Nessuna società corrispondente all'inserimento", vbInformation
    Me.ImpostaSocietà = ""
    Call ImpostaSocietà_AfterUpdate
    Resume exit_ImpostaSocietà_NotInList
End Sub

Private Sub ImpostaTurno_AfterUpdate()
    Me.AtletatXT.SetFocus
End Sub

Private Sub IscrizioniExcel_Click()
    Call IscrizioniToExcel(Replace(Me.SocietàTxt.Column(1), " ", ""))
End Sub

Private Sub SocietàTxt_Enter()
    If ImpostaSocietà <> Null Or ImpostaSocietà <> "" Then
        SocietàTxt = ImpostaSocietà
    End If
End Sub

Private Sub SocietàTxt_Exit(Cancel As Integer)
    If Not IsNull(SocietàTxt) Or SocietàTxt <> "" Then
        If SocietàTxt = DLookup("CodiceFittizio", "DimCodici") Then
            Dim risposta As Integer
            Beep
            risposta = MsgBox("ATTENZIONE!!!" & vbCr & vbLf & "Confermi l'assegnazione dell'Atleta alla Società FITTIZIA?" & vbCr & vbLf & "Premere 'ANNULLA' per modificare la società.", vbOKCancel + vbCritical + vbDefaultButton2, "Verifica assegnazione Società")
            If risposta = vbCancel Then
                DoCmd.CancelEvent
                SocietàTxt.SetFocus
                Exit Sub
            End If
        End If
        CodSocietà = SocietàTxt
    End If
End Sub

Private Sub SocietàTxt_NotInList(NewData As String, Response As Integer)
    DoCmd.CancelEvent
    Response = acDataErrContinue
    DoCmd.OpenForm "SceltaSocietà", acPreview, , "Società Like '*" & NewData & "*'", , acDialog, Me.Name & ";" & "SocietàTxt"
On Error GoTo err_CodSocietà_NotInList
    Me.SocietàTxt = Forms!SceltaSocietà!CodSocietà
    DoCmd.Close acForm, "sceltaSocietà"
exit_CodSocietà_NotInList:
    Exit Sub
err_CodSocietà_NotInList:
    MsgBox "Nessuna società corrispondente all'inserimento", vbInformation
    Me.SocietàTxt = Me.SocietàTxt.OldValue
    DoCmd.Close acForm, "sceltaSocietà"
    Resume exit_CodSocietà_NotInList
End Sub
