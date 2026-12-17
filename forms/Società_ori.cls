Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database   'Utilizza il tipo di ordinamento del database per i confronti fra stringhe
Option Explicit   ' obbligo di dichiarare le variabili (revisione fase 2, 16/12/2026)
Private Sub Cancella_Click()
On Error GoTo Err_Cancella_Click
    Dim risposta As Integer
    risposta = MsgBox("ATTENZIONE!!!!" & vbCrLf & "Confermi la cancellazione del record??", vbExclamation + vbYesNo + vbDefaultButton2, "Cancellazione Società")
    If risposta = vbYes Then
        DoCmd.SetWarnings False
        DoCmd.DoMenuItem A_FORMBAR, A_EDITMENU, A_SELECTRECORD_V2, , A_MENU_VER20
        DoCmd.DoMenuItem A_FORMBAR, A_EDITMENU, A_DELETE_V2, , A_MENU_VER20
        DoCmd.SetWarnings True
    End If
Exit_Cancella_Click:
    Exit Sub
Err_Cancella_Click:
    GestisciErrore "Cancella_Click"   ' revisione: messaggio + registro + ripristino avvisi (era: MsgBox Error$)
    Resume Exit_Cancella_Click

End Sub
Private Sub CercaCodSocietà_AfterUpdate()
    Dim PrefissoCodice As String
    Dim IdProvvisorio As String
    Dim Differenza As Integer
    'Response = acDataErrContinue
    DoCmd.OpenForm "SceltaSocietà", , , "CodSocietà Like '*" & Me.CercaCodSocietà & "'", , acDialog, Me.Name & ";" & "CercaSocietà"
On Error GoTo err_CercaCodSocietà_AfterUpdate
    Me.CercaSocietà = Forms!SceltaSocietà!CodSocietà
    DoCmd.Close acForm, "SceltaSocietà", acSaveNo
    If Not IsNull(Me.CercaSocietà) Then
        Call CercaSocietà_AfterUpdate
    End If
    Me.CercaSocietà = Null
    Me.CercaCodSocietà = Null
exit_CercaCodSocietà_AfterUpdate:
    Exit Sub
err_CercaCodSocietà_AfterUpdate:
    DoCmd.Close acForm, "sceltaSocietà"
    MsgBox "Nessuna società corrispondente all'inserimento", vbInformation
    Me.CercaSocietà = ""
    Me.CercaCodSocietà = Null
    Me.CodRegSocietà.SetFocus
    Resume exit_CercaCodSocietà_AfterUpdate
End Sub

Private Sub CercaSocietà_AfterUpdate()
    Dim rs As Object
    Set rs = Me.Recordset.Clone
    rs.FindFirst "[CodSocietà] = '" & Me![CercaSocietà] & "'"
    Me.Bookmark = rs.Bookmark
    Me.CodRegSocietà.SetFocus
End Sub

Private Sub CercaSocietà_NotInList(NewData As String, Response As Integer)
    Dim PrefissoCodice As String
    Dim IdProvvisorio As String
    Dim Differenza As Integer
    Response = acDataErrContinue
    DoCmd.OpenForm "SceltaSocietà", , , "Società Like '*" & NewData & "*'", , acDialog, Me.Name & ";" & "CercaSocietà"
On Error GoTo err_CercaSocietà_NotInList
    Me.CercaSocietà = Forms!SceltaSocietà!CodSocietà
    DoCmd.Close acForm, "SceltaSocietà", acSaveNo
    If Not IsNull(Me.CercaSocietà) Then
        Call CercaSocietà_AfterUpdate
    End If
    Me.CercaSocietà = Null
exit_CercaSocietà_NotInList:
    Exit Sub
err_CercaSocietà_NotInList:
    DoCmd.Close acForm, "sceltaSocietà"
    MsgBox "Nessuna società corrispondente all'inserimento", vbInformation
    Me.CercaSocietà = ""
    Resume exit_CercaSocietà_NotInList
End Sub

Private Sub Esci_Click()
On Error GoTo Err_Esci_Click
    DoCmd.Close
Exit_Esci_Click:
    Exit Sub
Err_Esci_Click:
    GestisciErrore "Esci_Click"   ' revisione: messaggio + registro + ripristino avvisi (era: MsgBox Error$)
    Resume Exit_Esci_Click
End Sub

Private Sub Form_AfterUpdate()
    If Me.CodProgrSocietà > 0 Then
        Me.CodSocietà = Me.CodRegSocietà & String(Forms!Parametri!LunghezzaProgressivo - Len(Me.CodProgrSocietà), "0") & Me.CodProgrSocietà
    End If
    If IsNull(Me.CodSocietà) Or Me.CodSocietà = "" Then
        Me.CodSocietà = Forms!Parametri!IdProvvisorio & Me.IdSocietà
    End If
    Me.Regione = Me.CodRegSocietà
End Sub

Private Sub Form_BeforeUpdate(Cancel As Integer)
    If IsNull(Me.CodRegSocietà) Or Me.CodRegSocietà = "" Then
        Cancel = True
        MsgBox "E'necessario valorizzare il codice regione", vbInformation, "Codice Regione mancante"
        Me.Undo
        Exit Sub
    End If
    If Me.CodProgrSocietà > 0 Then
        Me.CodSocietà = Me.CodRegSocietà & String(Forms!Parametri!LunghezzaProgressivo - Len(Me.CodProgrSocietà), "0") & Me.CodProgrSocietà
    End If
    If IsNull(Me.CodSocietà) Or Me.CodSocietà = "" Then
        Me.CodSocietà = Forms!Parametri!IdProvvisorio & Me.IdSocietà
    End If
    Me.Regione = Me.CodRegSocietà
End Sub

Private Sub Form_Close()
    DoCmd.SetWarnings False
    If Not IsNull(Me.OpenArgs) Then
        DoCmd.OpenForm (Me.OpenArgs)
    Else
        DoCmd.OpenForm "Inizio"
    End If
    DoCmd.SetWarnings True
End Sub

Private Sub Form_Current()
    Me.CodRegSocietà.SetFocus
End Sub

Private Sub Form_Error(DataErr As Integer, Response As Integer)
    Dim NuovaRiga As String
    Dim msg As String
    NuovaRiga = Chr$(13) & Chr$(10)
    Beep
    If DataErr = 3022 Then
        Dim TempControllo2 As Control
        Set TempControllo2 = Screen.ActiveControl
        If TempControllo2.Name = "Esci" Then
            Exit Sub
        End If
        msg = "La Società è già stata inserita"
        msg = msg & NuovaRiga
        msg = msg & "Modificare il campo Codice"
        Beep
        MsgBox msg, 16, "Valore duplicato"
        Response = DATA_ERRCONTINUE
        Me.CodProgrSocietà.SetFocus
    End If
End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
    Select Case KeyCode
        Case vbKeyF2
            DoCmd.RunCommand acCmdSaveRecord
            Me.CercaSocietà.SetFocus
        'Case vbKeyZ
            'If Shift And acCtrlMask > 0 Then
                'Call AbilitaModifiche_Click
            'End If
        'Case vbKeyP
            'If Shift And acCtrlMask > 0 Then
                'Me.CodRegSocietà.SetFocus
            'End If
        Case vbKeyF3
            DoCmd.RunCommand acCmdSaveRecord
            Me.CercaCodSocietà.SetFocus
        'Case vbKeyF4
            'Call AnnullaFiltro_Click
        Case vbKeyQ
            If Shift And acCtrlMask > 0 Then
                'ChiusuraTastiera = True   ' disattivata come in Società: variabile mai letta
                Call Esci_Click
            End If
    End Select
End Sub

Private Sub Form_Open(Cancel As Integer)
    Me.CodRegSocietà.DefaultValue = """" & Forms!Parametri!Regione & """"
End Sub

Private Sub Presso_Enter()
    If IsNull(Me.Società) Or Me.Società = "" Then
        Beep
        DoCmd.CancelEvent
        MsgBox "Attenzione!!!." & vbCr & vbLf & "E' obbligatorio inserire la ragione sociale della Società." & vbCr & vbLf & "Premere 'OK' per proseguire.", vbInformation, "Descrizione Società mancante"
        Me.Società.SetFocus
        Exit Sub
    End If
End Sub

Private Sub Società_AfterUpdate()
    Società = Format(Società, ">")
End Sub

Private Sub Stampa_Click()
On Error GoTo Err_Stampa_Click

    Dim stDocName As String

    stDocName = "ElencoSocietà3c"
    DoCmd.OpenReport stDocName, acPreview

Exit_Stampa_Click:
    Exit Sub

Err_Stampa_Click:
    GestisciErrore "Stampa_Click"   ' revisione: messaggio + registro + ripristino avvisi (era: MsgBox Err.Description)
    Resume Exit_Stampa_Click
End Sub
Private Sub NuovaSocietà_Click()
On Error GoTo Err_NuovaSocietà_Click
    DoCmd.GoToRecord , , acNewRec
    Me.CodRegSocietà.SetFocus
Exit_NuovaSocietà_Click:
    Exit Sub

Err_NuovaSocietà_Click:
    GestisciErrore "NuovaSocietà_Click"   ' revisione: messaggio + registro + ripristino avvisi (era: MsgBox Err.Description)
    Resume Exit_NuovaSocietà_Click

End Sub
