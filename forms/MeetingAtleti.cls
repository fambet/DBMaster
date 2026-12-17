Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database
Option Explicit
Sub annullaRecord()
    If (IsNull(Me.Cognome) Or Me.Cognome = "") Or (IsNull(Me.Nome) Or Me.Nome = "") Then
        Me.Undo
    End If
End Sub
Sub DisabilitaControlli()
    Dim Controllo As Control
    For Each Controllo In Me.Section(acDetail).Controls
        If Controllo.ControlType = acComboBox Or Controllo.ControlType = acTextBox Or Controllo.ControlType = acCheckBox Then
            Controllo.Locked = True
        End If
    Next
End Sub
Sub AbilitaControlli()
    Dim Controllo As Control

    For Each Controllo In Me.Section(acDetail).Controls
        If Controllo.ControlType = acComboBox Or Controllo.ControlType = acTextBox Or Controllo.ControlType = acCheckBox Then
            If Not Eval("'" & Controllo.Name & "' in ('DescCategoria','Teso')") Then
                Controllo.Locked = False
            End If
        End If
    Next
End Sub
Private Sub AbilitaModifiche_Click()
    Call AbilitaControlli
End Sub
Private Sub AnnoNascita_AfterUpdate()
    If AnnoNascita < 1900 And AnnoNascita > 50 Then
        AnnoNascita = AnnoNascita + 1900
    ElseIf AnnoNascita < 1900 Then
        AnnoNascita = AnnoNascita + 2000
    End If
    If DatePart("yyyy", DataNascita) <> AnnoNascita Then
        DataNascita = DateAdd("d", 0, "01/01/" & AnnoNascita)
    End If
    If SysCmd(acSysCmdGetObjectState, acForm, "ImpostaLocalitàMeeting") = acObjStateOpen Then
        Call aggiornaPrimatoCat
    End If
End Sub

Private Sub Annulla_Click()
    SocietàTxt = MeetingAtletiCodSocietà
    Cognome.SetFocus
End Sub
Private Sub CercaAtleta_AfterUpdate()
    Call annullaRecord
    If Not IsNull(CercaAtleta) And CercaAtleta <> "" Then
        DoCmd.Echo False
        DoCmd.GoToRecord , , acFirst
        Me.RecordsetClone.FindFirst "[IdAtleta] = " & Me![CercaAtleta]
        Me.Bookmark = Me.RecordsetClone.Bookmark
        Cognome.SetFocus
        CercaAtleta = ""
        DoCmd.Echo True
    End If
End Sub

Private Sub CercaAtleta_Enter()
    CercaAtleta.Requery
End Sub

Private Sub CercaAtleta_Exit(Cancel As Integer)
    Me.CodiceTasto = ""
End Sub

Private Sub CercaAtleta_NotInList(NewData As String, Response As Integer)
    Response = acDataErrContinue
    Me.CercaAtleta.Undo
    Me.Cognome.SetFocus
End Sub

Private Sub CercaCodiceAtleta_AfterUpdate()
    If Not IsNull(CercaCodiceAtleta) And CercaCodiceAtleta <> "" Then
        Me.RecordsetClone.FindFirst "[CodiceAtleta] Like '*" & Me![CercaCodiceAtleta] & "'"
        If Not Me.RecordsetClone.NoMatch Then
            Me.Bookmark = Me.RecordsetClone.Bookmark
            Cognome.SetFocus
        Else
            Beep
            MsgBox "Nessuna Corrispondenza con il codice inserito" & vbCrLf & "premere 'OK' per proseguire", vbInformation + vbOKOnly, "Ricerca fallita"
        End If
        CercaCodiceAtleta = ""
    End If
End Sub
Private Sub Cognome_AfterUpdate()
    If Forms!inizio!Comitato = "Uisp" Then
        Me.Cognome = CambiaAccento(Me.Cognome)
    End If
    Me.Cognome = StrConv(Me.Cognome, vbUpperCase)
End Sub

Private Sub DataNascita_AfterUpdate()
    If Not IsNull(DataNascita) Or DataNascita <> "" Then
        AnnoNascita = DatePart("yyyy", DataNascita)
    End If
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
    Dim risposta As Integer
    Beep
    risposta = MsgBox("Attenzione!!!" & vbCr & vbLf & "Confermate la cancellazione dell'atleta?" & vbCr & vbLf & "Premere 'OK' per confermare la cancellazione o 'ANNULLA' per annullare l'operazione", vbExclamation + vbOKCancel + vbDefaultButton1, "Cancellazione Atleta")
    If risposta = vbOK Then
        DoCmd.SetWarnings False
        DoCmd.DoMenuItem acFormBar, acEditMenu, 8, , acMenuVer70
        DoCmd.DoMenuItem acFormBar, acEditMenu, 6, , acMenuVer70
        DoCmd.SetWarnings True
    End If
Exit_Cancella_Click:
    Exit Sub
Err_Cancella_Click:
    GestisciErrore "Cancella_Click"   ' revisione: messaggio + registro + ripristino avvisi (era: MsgBox Err.Description)
    Resume Exit_Cancella_Click
End Sub
Private Sub Form_Activate()
On Error Resume Next
    If SysCmd(acSysCmdGetObjectState, acForm, "MeetingIscrizioni") > 0 And Forms!MeetingIscrizioni!AtletatXT <> "" Then
        DoCmd.Echo False
        If Me.IdAtleta <> Forms!MeetingIscrizioni!IdAtleta Then
            Me.RecordsetClone.FindFirst "[IdAtleta] = " & Forms!MeetingIscrizioni!IdAtleta
            Me.Bookmark = Me.RecordsetClone.Bookmark
        End If
        DoCmd.Echo True
        'Me.Filter = ""
        CodiceAtleta.SetFocus
        'DoCmd.FindRecord Forms!MeetingIscrizioni!CodiceAtleta
    End If
On Error GoTo 0
End Sub

Private Sub Form_AfterUpdate()
    'DoCmd.SetWarnings False
    'If Not Me.DataEntry Then
    'End If
    If DCount("CodiceAtleta", "MeetingIscritti", "CodiceAtleta=""" & Me.CodiceAtleta & """") > 0 Then
        DoCmd.SetWarnings False
        DoCmd.OpenQuery ("QCmdAggiornaIdGaraLocalità")
        DoCmd.SetWarnings True
        If Caricata("MeetingIscrizioni") Then
            Forms!MeetingIscrizioni.Refresh
        End If
    End If
    'DoCmd.OpenQuery ("QCmdAggiornaIdGaraLocalitàNC")
    'DoCmd.OpenQuery ("QCmdAggiornaIdGaraLocalità")
    'DoCmd.SetWarnings True
    If Me.OpenArgs = "MeetingIscrizioni" Then
        If Forms!MeetingIscrizioni!AtletatXT = "" Then
            Dim RcsIscritti As Object
            Set RcsIscritti = CreateObject("ADODB.Recordset")   ' late binding (era: As New ADODB.Recordset)
            RcsIscritti.Open "MeetingIscritti", CurrentProject.Connection, adOpenKeyset, adLockOptimistic
            RcsIscritti.AddNew
            RcsIscritti!IdLocalità = Forms!ImpostaLocalitàMeeting!CercaLocalità
            RcsIscritti!CodiceAtleta = Me!CodiceAtleta
            RcsIscritti.Update
            RcsIscritti.Close
            Set RcsIscritti = Nothing
            Forms!MeetingIscrizioni!CodiceAtletaTxt.Requery
            Forms!MeetingIscrizioni!AtletatXT.Requery
            Forms!MeetingIscrizioni.Requery
            Forms!MeetingIscrizioni.RecordsetClone.FindFirst "[CodiceAtleta] = '" & Me![CodiceAtleta] & "'"
            Forms!MeetingIscrizioni.Bookmark = Forms!MeetingIscrizioni.RecordsetClone.Bookmark
            Forms!MeetingIscrizioni.SetFocus
            DoCmd.Close acForm, "MeetingAtleti"
        End If
    Else
        If SysCmd(acSysCmdGetObjectState, acForm, "MeetingIscrizioni") = 1 Then
            Forms!MeetingIscrizioni.Refresh
        End If
    End If
    'Call aggRecordIscrizioneM(Me.CodiceAtleta)
End Sub
Private Sub Form_BeforeUpdate(Cancel As Integer)
On Error GoTo err_Form_BeforeUpdate
    Dim risposta As Integer
    Dim Codice As String
    Dim codicePrecedente As String
    Dim codiceProvvisorio As String
    Dim uisp As Boolean

    If IsNull(Cognome) Or Cognome = "" Then
        Beep
        DoCmd.CancelEvent
        MsgBox "Attenzione!!!." & vbCr & vbLf & "E' obbligatorio inserire il nome Atleta." & vbCr & vbLf & "Premere 'OK' per proseguire.", vbInformation, "nome Atleta mancante"
        Cognome.SetFocus
        Exit Sub
    End If
    If IsNull(Sesso) Or Sesso = "" Then
        Beep
        DoCmd.CancelEvent
        MsgBox "Attenzione!!!." & vbCr & vbLf & "E' obbligatorio definire se l'atleta è maschio o femmina." & vbCr & vbLf & "Premere 'OK' per proseguire.", vbInformation, "maschio o femmina mancante"
        Sesso.SetFocus
        Exit Sub
    End If
    If IsNull(AnnoNascita) Then
        Beep
        DoCmd.CancelEvent
        MsgBox "Attenzione!!!." & vbCr & vbLf & "E' obbligatorio inserire l'anno di nascita dell'atleta." & vbCr & vbLf & "Premere 'OK' per proseguire.", vbInformation, "mascio o femmina mancante"
        AnnoNascita.SetFocus
        Exit Sub
    End If
    If IsNull(SocietàTxt) Or SocietàTxt = "" Then
        Beep
        DoCmd.CancelEvent
        MsgBox "Attenzione!!!." & vbCr & vbLf & "E' obbligatorio inserire la Società di appartenenza dell'Atleta." & vbCr & vbLf & "Premere 'OK' per proseguire.", vbInformation, "Manca Società"
        SocietàTxt.SetFocus
        Exit Sub
    End If
    Me.Atleta = StrConv(Me.Cognome & " " & Me.Nome, vbProperCase)
    If DCount("CodiceAtleta", "MeetingAtleti", "Atleta = """ & Me.Atleta & """ and Sesso = '" & Sesso & "' and AnnoNascita = " & AnnoNascita) > 1 Then
        Beep
        risposta = MsgBox("Attenzione!!!" & vbCr & vbLf & "Esistono più atleti in archivio con lo stesso nome verificare di non inserire doppioni." & vbCr & vbLf & "Premere 'OK' per proseguire o 'Annulla' per ripetere l'inserimento", vbInformation + vbOKCancel, "Avviso Atleta doppio")
        If risposta = vbCancel Then
            DoCmd.CancelEvent
            SocietàTxt = MeetingAtletiCodSocietà
            Cognome.SetFocus
            Exit Sub
        End If
    End If
    codicePrecedente = Nz(Me.CodiceAtleta.OldValue, "")
    Codice = Trim$(Nz(Me.CodiceAtleta.Value, ""))
    If Me.NewRecord Or StrComp(Codice, codicePrecedente, vbBinaryCompare) <> 0 Then
        If IsNull(Me.IdAtleta) Then Err.Raise vbObjectError + 1050, , "L'identificativo dell'atleta non è stato assegnato."
        codiceProvvisorio = "X" & CStr(Me.IdAtleta)
        If Len(Codice) = 0 Then Codice = codiceProvvisorio
        uisp = ArchivioAtletiUisp()
        If StrComp(Codice, codiceProvvisorio, vbTextCompare) = 0 Then
            Codice = codiceProvvisorio
        ElseIf uisp Then
            Codice = UCase$(Codice)
            If Len(Codice) <> 16 Or Codice Like "*[!A-Z0-9]*" Then
                MsgBox "Inserire un codice fiscale di 16 caratteri oppure lasciare vuoto per assegnare un codice provvisorio.", vbExclamation
                Cancel = True
                Me.CodiceAtleta.SetFocus
                Exit Sub
            End If
        ElseIf Len(Codice) > 12 Or Codice Like "*[!0-9]*" Or Len(Replace(Codice, "0", "")) = 0 Then
            MsgBox "Inserire il codice nazionale FIN oppure lasciare vuoto per assegnare un codice provvisorio.", vbExclamation
            Cancel = True
            Me.CodiceAtleta.SetFocus
            Exit Sub
        End If
        If DCount("*", "MeetingAtleti", "[CodiceAtleta]='" & Codice & "' AND [IdAtleta]<>" & Me.IdAtleta) > 0 Then
            MsgBox "Il codice indicato è già assegnato a un altro atleta.", vbExclamation
            Cancel = True
            Me.CodiceAtleta.SetFocus
            Exit Sub
        End If
        Me.CodiceAtleta.Value = Codice
        If uisp And Codice <> codiceProvvisorio Then Me.CodFiscale = Codice
    End If
    Exit Sub

err_Form_BeforeUpdate:
    Cancel = True
    MsgBox Err.Description, vbExclamation
End Sub

Private Function ArchivioAtletiUisp() As Boolean
    Dim Comitato As String
    If CurrentProject.AllForms("Inizio").IsLoaded Then
        Comitato = Nz(Forms!inizio!Comitato, "")
    Else
        Comitato = Nz(DLookup("[Command]", "Parametri"), "")
    End If
    ArchivioAtletiUisp = (StrComp(Comitato, "UISP", vbTextCompare) = 0)
End Function
Private Sub Form_Close()
    If SysCmd(acSysCmdGetObjectState, acForm, "SceltaSocietà") = acObjStateOpen Then
        DoCmd.Close acForm, "SceltaSocietà"
    End If
    Call ChiudiMaschera(Me.OpenArgs, Me.Name)
End Sub
Private Sub Form_Current()
    If Not Me.NewRecord Then
        Call DisabilitaControlli
        SocietàTxt = MeetingAtletiCodSocietà
    Else
        Call AbilitaControlli
        SocietàTxt = ""
    End If
    Me.CodiceAtleta.SetFocus
    If Me.CurrentView = 2 Then
        DoCmd.Maximize
        Me.MenuBar = "Vuota"
        Me.KeyPreview = False
        DoCmd.DoMenuItem acFormBar, acEditMenu, 8, , acMenuVer70
    Else
        DoCmd.Restore
        Me.MenuBar = ""
        Me.KeyPreview = True
    End If
End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
    Select Case KeyCode
        Case vbKeyF2
            Me.ImpostaSocietà.SetFocus
        Case vbKeyF3
            Me.CodiceTasto = KeyCode
            Me.CercaAtleta.SetFocus
        Case vbKeyF9
            'If Shift And acCtrlMask > 0 Then
                Call AbilitaModifiche_Click
            'End If
        'Case vbKeyF3
            'Me.FiltroCategoria.SetFocus
        'Case vbKeyF4
            'Call AnnullaFiltro_Click
        'Case vbKeyQ
            'If Shift And acCtrlMask > 0 Then
                'ChiusuraTastiera = True
                'Call Esci_Click
            'End If
    End Select
End Sub

Private Sub Form_Open(Cancel As Integer)
    Dim mostraVeterano As Boolean
    If CurrentProject.AllForms("Inizio").IsLoaded Then
        mostraVeterano = (StrComp(Trim$(Nz(Forms!inizio!Comitato, "")), "FIN", vbTextCompare) = 0)
    End If
    Me.Veterano.Visible = mostraVeterano
    Me.LbalVeterano.Visible = mostraVeterano
    Me.Veterano.ColumnHidden = Not mostraVeterano
    Call DisabilitaControlli
    If ArchivioAtletiUisp() Then
        Me.Etichetta73.Caption = "Codice fiscale"
        Me.CodFiscale.Visible = False
    Else
        Me.Etichetta73.Caption = "Codice atleta FIN"
    End If
    If Not Me.DataEntry Then
        Me.Filter = ""
        Me.OrderBy = ""
        Me.OrderByOn = True
        Me.FilterOn = True
    End If
End Sub

Private Sub ImpostaSocietà_Exit(Cancel As Integer)
    Call annullaRecord
    If IsNull(Me.CodiceTasto) Or Me.CodiceTasto <> vbKeyF3 Then
        If ImpostaSocietà <> "" Then
            Me.Filter = "CodSocietà = '" & ImpostaSocietà & "'"
            Me.FilterOn = True
        Else
            Me.FilterOn = False
        End If
        Me.CodiceAtleta.SetFocus
        'Atleta.Requery
    End If
    Me.CodiceTasto = ""
End Sub
Private Sub ImpostaSocietà_NotInList(NewData As String, Response As Integer)
    Response = acDataErrContinue
    DoCmd.OpenForm "SceltaSocietà", , , "Società Like '*" & NewData & "*'", , acDialog, Me.Name & ";" & "ImpostaSocietà"
On Error GoTo err_ImpostaSocietà_NotInList
    Me.ImpostaSocietà = Forms!SceltaSocietà!CodSocietà
    DoCmd.Close acForm, "SceltaSocietà", acSaveNo
exit_ImpostaSocietà_NotInList:
    Exit Sub
err_ImpostaSocietà_NotInList:
    DoCmd.Close acForm, "sceltaSocietà"
    MsgBox "Nessuna società corrispondente all'inserimento", vbInformation
    Me.ImpostaSocietà = ""
    Resume exit_ImpostaSocietà_NotInList
End Sub

Private Sub Nome_AfterUpdate()
    If Forms!inizio!Comitato = "Uisp" Then
        Me.Nome = CambiaAccento(Me.Nome)
    End If
    Me.Nome = StrConv(Me.Nome, vbUpperCase)
End Sub
Private Sub SocietàTxt_AfterUpdate()
    If SocietàTxt <> "" Then
        MeetingAtletiCodSocietà = SocietàTxt
    End If
End Sub
Private Sub SocietàTxt_Enter()
    If Me.SocietàTxt = "" And ImpostaSocietà <> "" Then
        Me.SocietàTxt = ImpostaSocietà
        SocietàTxt_AfterUpdate
    End If
End Sub
Private Sub SocietàTxt_NotInList(NewData As String, Response As Integer)
    Dim PrefissoCodice As String
    Dim IdProvvisorio As String
    Dim Differenza As Integer
    Response = acDataErrContinue
    DoCmd.OpenForm "SceltaSocietà", , , "Società Like '*" & NewData & "*'", , acDialog, Me.Name & ";" & "SocietàTxt"
On Error GoTo err_SocietàTxt_NotInList
    Me.SocietàTxt = Forms!SceltaSocietà!CodSocietà
    MeetingAtletiCodSocietà = Me.SocietàTxt
    DoCmd.Close acForm, "SceltaSocietà", acSaveNo
exit_SocietàTxt_NotInList:
    Exit Sub
err_SocietàTxt_NotInList:
    DoCmd.Close acForm, "sceltaSocietà"
    MsgBox "Nessuna società corrispondente all'inserimento", vbInformation
    Me.SocietàTxt = ""
    Resume exit_SocietàTxt_NotInList
End Sub

Private Sub TipoAtleta_Enter()
    If IsNull(Me.TipoAtleta) Or Me.TipoAtleta = "" Then
        If Me.AnnoNascita > 0 Then
            If Forms!inizio!Stagione - Me.AnnoNascita <= 17 Then
                Me.TipoAtleta = "A"
            Else
                Me.TipoAtleta = "M"
            End If
        End If
    End If
End Sub
