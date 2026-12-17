Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database
Option Explicit
Sub OrdinamentoTempi()
On Error Resume Next
    Dim rcsLocalità As Object
    Set rcsLocalità = CreateObject("ADODB.Recordset")   ' late binding (era: As New ADODB.Recordset)
    rcsLocalità.Open "select Località.* from Località where Località.IdLocalità = " & Forms!ImpostaLocalitàMeeting!CercaLocalità, CurrentProject.Connection, adOpenKeyset, adLockOptimistic
    rcsLocalità!OrdinamentoTempi = 1
    rcsLocalità.Update
    rcsLocalità.Close
    Forms!LocalitàDati.Requery
End Sub
Private Sub Cancella_Click()
    Dim RcsSelezioneSocieta As Object
    Set RcsSelezioneSocieta = CreateObject("ADODB.Recordset")   ' late binding (era: As New ADODB.Recordset)
    Dim risposta As Integer
    Dim VarTabella As Variant

    risposta = MsgBox("ATTENZIONE!!!" & vbCrLf & vbCrLf & "SARANNO ELIMINATE TUTTE LE ISCRIZIONI DELLE SOCIETA SELEZIONATE", vbExclamation + vbOKCancel + vbDefaultButton2, "Cancellazione Iscrizioni per Società")
    If risposta = vbOK Then
        CurrentDb.Execute "Delete * from SelezioneCodSocietaTemp"
        RcsSelezioneSocieta.Open "SelezioneCodSocietaTemp", CurrentProject.Connection, adOpenKeyset, adLockOptimistic
        For Each VarTabella In LboSelezioneSocieta.ItemsSelected
            RcsSelezioneSocieta.AddNew
            RcsSelezioneSocieta!CodSocieta = LboSelezioneSocieta.Column(0, VarTabella)
            RcsSelezioneSocieta.Update
        Next
        Set RcsSelezioneSocieta = Nothing
        DoCmd.SetWarnings False
        DoCmd.OpenQuery ("CmdCancIscrittiGaraSocieta")
        DoCmd.OpenQuery ("CmdCancStaffetteSocieta")
        DoCmd.SetWarnings True
        CurrentDb.Execute "Delete * from SelezioneCodSocietaTemp"
    End If
End Sub

Private Sub Deselezione_Click()
    Dim IntIndice As Variant
    For IntIndice = 0 To LboSelezioneSocieta.ListCount - 1
        LboSelezioneSocieta.Selected(IntIndice) = False
    Next
    Me.Refresh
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

Private Sub Form_Activate()
    LocalitàTxt = Forms!ImpostaLocalitàMeeting!CercaLocalità.Column(1)
End Sub

Private Sub Form_Close()
    Call ChiudiMaschera(Me.OpenArgs, Me.Name)
End Sub

Private Sub Seleziona_Click()
    Dim IntIndice As Variant
    For IntIndice = 0 To LboSelezioneSocieta.ListCount - 1
        LboSelezioneSocieta.Selected(IntIndice) = True
    Next
End Sub
