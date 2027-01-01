Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database   'Utilizza il tipo di ordinamento del database per i confronti fra stringhe
Option Explicit
Dim risposta As Integer

Private Sub AiutoGruppi_Click()
     MsgBox "Associare uguale gruppo (un numero qualsiasi) alle gare che devono essere considerate " & _
        "appartenenti alla stessa combinata. La penalita è applicata nel caso di non partecipazione " & _
        "alla gara (assenza o squalifica), se valorizzata ad un valore superiore a 900 significa " & _
        "l'esclusione dalla classifica per l'Atleta a cui viene applicata."
End Sub

Private Sub Cancella_Click()
    On Error GoTo Err_Cancella_Click
    Dim ConfermaCanc As Integer
    DoCmd.SetWarnings False
    Beep
    ConfermaCanc = MsgBox("ATTENZIONE!!!" & vbCrLf & "Confermando la cancellazione verranno eliminati tutti i dati relativi alle iscrizioni e risultati della Località selezionata." & vbCrLf & "Confermi la cancellazione del record?", vbOKCancel + vbDefaultButton2, "Cancellazione record")
    If ConfermaCanc = 1 Then
        DoCmd.DoMenuItem A_FORMBAR, A_EDITMENU, A_SELECTRECORD_V2, , A_MENU_VER20
        DoCmd.DoMenuItem A_FORMBAR, A_EDITMENU, A_DELETE_V2, , A_MENU_VER20
        ' 01/01/2027: via anche il carico CSV della manifestazione cancellata.
        CarichiCancellaOrfani
    Else
        Exit Sub
    End If
Exit_Cancella_Click:
    DoCmd.SetWarnings True
    Exit Sub
Err_Cancella_Click:
    GestisciErrore "Cancella_Click"   ' revisione: messaggio + registro + ripristino avvisi (era: MsgBox Error$)
    Resume Exit_Cancella_Click
End Sub

Private Sub CercaLocalità_Click()
    Me.RecordsetClone.FindFirst "[IdLocalità] = " & Me![CercaLocalità]
    Me.Bookmark = Me.RecordsetClone.Bookmark
End Sub



Private Sub CopiaPuntiGara_Click()
On Error GoTo error_CopiaPuntiGara_Click
    CurrentDb.Execute "UPDATE Punteggi SET Punteggi.PuntiCombinata = [Punteggio] WHERE " & _
    "Punteggi.IdLocalità=" & Me.IdLocalità
    Me.LocalitàPuntiCombinata.Requery
exit_CopiaPuntiGara_Click:
    Exit Sub
error_CopiaPuntiGara_Click:
    GestisciErrore "CopiaPuntiGara_Click"   ' revisione: messaggio + registro + ripristino avvisi (era: MsgBox Err.Description)
    Resume exit_CopiaPuntiGara_Click
End Sub

Private Sub DivisoreCoefficiente_KeyDown(KeyCode As Integer, Shift As Integer)
    On Error Resume Next
    Select Case KeyCode
        Case vbKeyTab, vbKeyReturn
            Forms!Località!LocalitàPuntiGara.SetFocus
    End Select
End Sub

Private Sub DivisoreCoefficiente2_KeyDown(KeyCode As Integer, Shift As Integer)
    On Error Resume Next
    Select Case KeyCode
        Case vbKeyTab, vbKeyReturn
            Forms!Località!LocalitàPuntiGara2.SetFocus
    End Select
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
    CercaLocalità = IdLocalità
    Dim pagina As Integer
    Me.TabCtl0.Pages("Dati Generali").SetFocus
    Me.Località.SetFocus
    pagina = Me!TabCtl0.Value
End Sub

Private Sub Form_Open(Cancel As Integer)
    If Caricata("ImpostaLocalitàMeeting") Then
        Me.RecordsetClone.FindFirst "[IdLocalità] = " & Forms!ImpostaLocalitàMeeting!CercaLocalità
        If Not Me.RecordsetClone.NoMatch Then
            Me.Bookmark = Me.RecordsetClone.Bookmark
        End If
    End If
End Sub

Private Sub Località_AfterUpdate()
    Località = CorreggiIMStringa(Località)
    TipoCampionato = 99
    Comitato = DLookup("regione", "parametriloc")
    Me!LocalitàDatiG.Form!TipoCampionato.Requery
End Sub

Private Sub LocalitàPuntiGara_Enter()
    Forms!Località!LocalitàPuntiGara.Form!Graduatoria.SetFocus
End Sub

Private Sub PunteggioMinimoCombinata_KeyDown(KeyCode As Integer, Shift As Integer)
    On Error Resume Next
    Select Case KeyCode
        Case vbKeyTab, vbKeyReturn
            Forms!Località!DescIdCombinata.SetFocus
    End Select
End Sub
Private Sub CLSocietaWeb_AfterUpdate()
    Dim percorsoWebIndice As String
    Dim NomeFileLoc As String

    DoCmd.RunCommand acCmdSaveRecord
    Forms!LocalitàDati.Requery
    NomeFileLoc = NomefileLocalita
    percorsoWebIndice = PercorsoDatabase & "appoggiofile\web\" & NomeFileLoc & "\" & NomeFileLoc & ".htm"
    'If Me.ClSocietaWeb = True Then
        Kill percorsoWebIndice
    'End If
    Call CreaIndiceGare
End Sub

Private Sub QuoteIscrizioniFisse_KeyDown(KeyCode As Integer, Shift As Integer)
    On Error Resume Next
    Select Case KeyCode
        Case vbKeyTab, vbKeyReturn
            Forms!Località!QuotePerGara.SetFocus
    End Select
End Sub

Private Sub QuotePerGara_Enter()
    DoCmd.GoToRecord , , acLast
    Forms!Località!QuotePerGara.Form!NumGare.SetFocus
End Sub

Private Sub QuotePerStaffetta_Enter()
    DoCmd.GoToRecord , , acLast
    Forms!Località!QuotePerStaffetta.Form!NumGare.SetFocus
End Sub

Private Sub SqualificaCombinata_AfterUpdate()
    If Me.SqualificaCombinata = -1 Then
        Me.lblPenalitaSqualifica.Visible = True
        Me.PenalitaSqualifica.Visible = True
    Else
        Me.lblPenalitaSqualifica.Visible = False
        Me.PenalitaSqualifica.Visible = False
        Me.PenalitaSqualifica = 0
    End If
End Sub

Private Sub TabCtl0_Change()
    Dim pagina As Integer
    pagina = Me!TabCtl0.Value
    If Me!TabCtl0.Pages(pagina).Name = "Dati Generali" Then
        Me.Località.Enabled = True
        Me.Località.SetFocus
    Else
        Me.Località.Enabled = False
    End If

    If Me!TabCtl0.Pages(pagina).Name = "Combinata" Then
        If Me.SqualificaCombinata = -1 Then
            Me.lblPenalitaSqualifica.Visible = True
            Me.PenalitaSqualifica.Visible = True
        Else
            Me.lblPenalitaSqualifica.Visible = False
            Me.PenalitaSqualifica.Visible = False
        End If
    End If

    If IsNull(Me.IdLocalità) Then
        Me.TabCtl0.Pages(0).SetFocus
        Me.Località.SetFocus
    End If
End Sub
