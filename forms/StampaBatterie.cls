Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database   'Utilizza il tipo di ordinamento del database per i confronti fra stringhe
Option Explicit

Private Sub Cerca_Click()
On Error GoTo Err_Cerca_Click
    Dim risposta As Integer
    risposta = MsgBox("ATTENZIONE!!!!" & vbCrLf & vbCrLf & "PER OTTENERE IL CORRETTO ORDINAMENTO DELLE BATTERIE DEVE ESSERE STATA EFFETTUATA L'ELABORAZIONE DEL PROGRAMMA GARE CON TUTTE LE VARIAZIONI INTERVENUTE", vbInformation + vbOKCancel + vbDefaultButton1, "AVVISO")
    If risposta = vbCancel Then
        Exit Sub
    End If
    DoCmd.SetWarnings False
    Dim i As Integer
    Dim FinestraDialogo As Integer
    Dim Messaggio As String
    Dim rcsSelgare As Object
    Set rcsSelgare = CreateObject("ADODB.Recordset")   ' late binding (era: As New ADODB.Recordset)
    Dim VarTabella As Variant
    Dim sqlCrono As String


    CurrentDb.Execute "Delete * From StampaCartelliniSelGara"
    rcsSelgare.Open "StampaCartelliniSelGara", CurrentProject.Connection, adOpenKeyset, adLockOptimistic
    For Each VarTabella In SelezioneGara.ItemsSelected
        rcsSelgare.AddNew
        rcsSelgare!IdGaraLocalità = SelezioneGara.Column(2, VarTabella)
        rcsSelgare.Update
    Next

    DoCmd.Hourglass False
    Dim DocName As String
    Dim LinkCriteria As String
    Call AggStaffetteRigaAtleti
    DocName = "MeetingStampaProgramma2"
    DoCmd.OpenReport DocName, acViewPreview
    DoCmd.SetWarnings True
    Set rcsSelgare = Nothing

Exit_Cerca_Click:
On Error Resume Next
    DoCmd.DeleteObject acTable, "seriecronoappoggio"
    Set rcsSelgare = Nothing
    Exit Sub

Err_Cerca_Click:
    GestisciErrore "Cerca_Click"   ' revisione: messaggio + registro + ripristino avvisi (era: MsgBox Error$)
    Resume Exit_Cerca_Click
End Sub
Private Sub Deselezione_Click()
    Dim IntIndice As Variant
    For IntIndice = 0 To SelezioneGara.ListCount - 1
        SelezioneGara.Selected(IntIndice) = True
    Next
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
    Call ChiudiMaschera(Me.OpenArgs, Me.Name)
End Sub
Private Sub Form_Open(Cancel As Integer)
    Dim risposta As Integer
    'Call ControlloNumGaraDoppi
    SelezioneGara = DLookup("IdGaraLocalità", "QGareLocalitàNoStaffette")
End Sub
Private Sub Seleziona_Click()
    Dim IntIndice As Variant
    For IntIndice = 0 To SelezioneGara.ListCount - 1
        SelezioneGara.Selected(IntIndice) = False
    Next
    Me.Refresh
End Sub
