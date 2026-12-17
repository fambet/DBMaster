Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database   'Utilizza il tipo di ordinamento del database per i confronti fra stringhe
Option Explicit   ' obbligo di dichiarare le variabili (revisione fase 2, 16/12/2026)

Private Sub CercaLocalità_AfterUpdate()
    Dim Messaggio As String
    Dim ConfermCanc As Integer

Messaggio = "Attenzione!!!" & Chr$(13) & Chr$(10)
Messaggio = Messaggio & "Confermando l'operazione verranno azzerrate tutte le iscrizioni" & Chr$(13) & Chr$(10)
Messaggio = Messaggio & "della località selezionata"
Beep
ConfermCanc = MsgBox(Messaggio, 305, "Avviso cancellazione iscrizioni")
If ConfermCanc = 1 Then
    DoCmd.SetWarnings False
    DoCmd.Hourglass True
    DoCmd.OpenQuery "CancMeetingStoriaPerAccodamento"
    DoCmd.OpenQuery "AccodaMeetingStoria"
    DoCmd.OpenQuery "RipristinoLocalità"
    DoCmd.OpenQuery "RipristinoProgressivoLocalità"
    DoCmd.Close
    DoCmd.SetWarnings True
    DoCmd.Hourglass False
    Forms!ImpostaLocalitàMeeting!CercaLocalità = CercaLocalità
    Forms!inizio.Visible = True
End If

End Sub

Private Sub Enter_Click()
Dim Messaggio As String
Dim ConfermCanc As Integer
Messaggio = "Attenzione!!!" & Chr$(13) & Chr$(10)
Messaggio = Messaggio & "Confermando l'operazione verranno azzerrate tutte le iscrizioni" & Chr$(13) & Chr$(10)
Messaggio = Messaggio & "della località selezionata"
Beep
ConfermCanc = MsgBox(Messaggio, 305, "Avviso cancellazione iscrizioni")
If ConfermCanc = 1 Then
    DoCmd.SetWarnings False
    DoCmd.Hourglass True
    'DoCmd OpenQuery "AccodaMeetingStoria"
    DoCmd.OpenQuery "RipristinoLocalità"
    DoCmd.OpenQuery "RipristinoProgressivoLocalità"
    DoCmd.Close
    DoCmd.SetWarnings True
    DoCmd.Hourglass False
    Forms!inizio.Visible = True
End If

End Sub

Private Sub Esci_Click()
On Error GoTo Err_Esci_Click

    DoCmd.Close
    Forms!inizio.Visible = True

Exit_Esci_Click:
    Exit Sub

Err_Esci_Click:
    GestisciErrore "Esci_Click"   ' revisione: messaggio + registro + ripristino avvisi (era: MsgBox Error$)
    Resume Exit_Esci_Click

End Sub

Private Sub Form_Close()

Forms!inizio.Visible = True

End Sub

Private Sub Form_Open(Cancel As Integer)

CercaLocalità = Forms!ImpostaLocalitàMeeting!CercaLocalità

End Sub

Private Sub Pulsante50_Click()
On Error GoTo Err_Pulsante50_Click


    DoCmd.GoToRecord , , A_NEWREC

Exit_Pulsante50_Click:
    Exit Sub

Err_Pulsante50_Click:
    GestisciErrore "Pulsante50_Click"   ' revisione: messaggio + registro + ripristino avvisi (era: MsgBox Error$)
    Resume Exit_Pulsante50_Click

End Sub
