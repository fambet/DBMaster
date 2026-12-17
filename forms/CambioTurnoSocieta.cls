Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database
Option Explicit
Private Sub CambioTurno_Click()
On Error GoTo Error_CambioTurno_Click
    Dim db As Object
    Dim QdfCambioTurno As Object

    DoCmd.SetWarnings False
    Set db = CurrentDb()
    Set QdfCambioTurno = db.QueryDefs("QcmdAggTurnoSocietà")
    QdfCambioTurno.Parameters("TurnoImp") = Me.Turno
    QdfCambioTurno.Parameters("CodSocImp") = Me.ImpostaSocietà
    QdfCambioTurno.Execute
    QdfCambioTurno.Close
    db.Close

Exit_CambioTurno_Click:
    DoCmd.SetWarnings True
    DoCmd.Echo True
    Exit Sub
Error_CambioTurno_Click:
    GestisciErrore "CambioTurno_Click"   ' revisione: messaggio + registro + ripristino avvisi (era: MsgBox Err.Description)
    Resume Exit_CambioTurno_Click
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
Private Sub Comando1_Click()
On Error GoTo Err_Comando1_Click


    Screen.PreviousControl.SetFocus
    DoCmd.DoMenuItem acFormBar, acEditMenu, 10, , acMenuVer70

Exit_Comando1_Click:
    Exit Sub

Err_Comando1_Click:
    GestisciErrore "Comando1_Click"   ' revisione: messaggio + registro + ripristino avvisi (era: MsgBox Err.Description)
    Resume Exit_Comando1_Click

End Sub

Private Sub Form_Activate()
    LocalitàTxt = Forms!ImpostaLocalitàMeeting!CercaLocalità.Column(1)
End Sub

Private Sub Form_Close()
   Call ChiudiMaschera(Me.OpenArgs, Me.Name)
End Sub

Private Sub ImpostaSocietà_NotInList(NewData As String, Response As Integer)
    DoCmd.CancelEvent
    Response = acDataErrContinue
    DoCmd.OpenForm "SceltaSocietà", , , "Società Like '*" & NewData & "*'", , , Me.Name & ";" & "ImpostaSocietà"
End Sub
