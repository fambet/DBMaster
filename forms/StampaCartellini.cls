Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database   'Utilizza il tipo di ordinamento del database per i confronti fra stringhe
Option Explicit

Private Sub Cerca_Click()
On Error GoTo Err_Cerca_Click
    Dim db As Object
    Dim cmdIscrizioni As Object
    Dim IscrizioniQ As Object
    Dim i As Integer
    Dim FinestraDialogo As Integer
    Dim Messaggio As String
    Dim risposta As Integer
    Dim rcsSelgare As Object
    Dim VarTabella

    Forms!ImpostaLocalitàMeeting!StCartellinoPartenza = Partenza
    Forms!ImpostaLocalitàMeeting!StCartellinoFine = Fine
    'Forms!ImpostaLocalitàmeeting!TipoStampaCartellini = TipoStampa
    Forms!ImpostaLocalitàMeeting!SelezioneGara = SelezioneGara
    Forms!ImpostaLocalitàMeeting!Registrazione = 0

    CurrentDb.Execute "Delete * From StampaCartelliniSelGara"
    Set rcsSelgare = CurrentDb.OpenRecordset("StampaCartelliniSelGara")
    For Each VarTabella In SelezioneGara.ItemsSelected
        rcsSelgare.AddNew
        rcsSelgare!IdGaraLocalità = SelezioneGara.Column(2, VarTabella)
        rcsSelgare.Update
    Next

    'If TipoStampa = 2 Then
        Set db = CurrentDb()
        Set cmdIscrizioni = db.QueryDefs("QryMeetingIscrizioni")
        cmdIscrizioni.Parameters("[Forms]![ImpostaLocalitàMeeting]![CercaLocalità]") = [Forms]![ImpostaLocalitàMeeting]![CercaLocalità]
        Set IscrizioniQ = cmdIscrizioni.OpenRecordset()
        Do Until IscrizioniQ.EOF
            i = i + 1
            IscrizioniQ.Edit
            IscrizioniQ!RecordCartellino = i
            IscrizioniQ.Update
            IscrizioniQ.MoveNext
        Loop
    'End If
    DoCmd.Hourglass False
    Dim DocName As String
    Dim LinkCriteria As String

    If Me.ModuloFin = 2 Then
        DocName = "StampaCartellini_fincatura"
    Else
        DocName = "StampaCartelliniFin"
    End If
    DoCmd.OpenReport DocName, acViewPreview
    DoCmd.SetWarnings True

Exit_Cerca_Click:
    On Error Resume Next
    Set cmdIscrizioni = Nothing
    Set IscrizioniQ = Nothing
    Set rcsSelgare = Nothing
    Exit Sub
Err_Cerca_Click:
    GestisciErrore "Cerca_Click"   ' revisione: messaggio + registro + ripristino avvisi (era: MsgBox Error$)
    Resume Exit_Cerca_Click
End Sub

Private Sub Deselezione_Click()
    Dim IntIndice As Variant
    For IntIndice = 0 To SelezioneGara.ListCount - 1
        SelezioneGara.Selected(IntIndice) = False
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

Private Sub Form_Close()
    DoCmd.SetWarnings False
    If Not IsNull(Me.OpenArgs) Then
        DoCmd.OpenForm (Me.OpenArgs)
    Else
        DoCmd.OpenForm "Inizio"
    End If
    DoCmd.SetWarnings True
End Sub
Private Sub Form_Open(Cancel As Integer)
    SelezioneGara = DLookup("IdGaraLocalità", "QGareLocalitàNoStaffette")
    NumPartenti = [Forms]![ImpostaLocalitàMeeting]![NumCorsie]
End Sub

Private Sub Seleziona_Click()
    Dim IntIndice As Variant
    For IntIndice = 0 To SelezioneGara.ListCount - 1
        SelezioneGara.Selected(IntIndice) = True
    Next
End Sub

Private Sub TipoStampa_AfterUpdate()
    'If TipoStampa = 2 Then
        'Partenza.Enabled = True
        'Fine.Enabled = True
        'SelezioneGara.Enabled = False
        'Fine = 1
        'Partenza.SetFocus
        'Call Seleziona_Click
    'Else
        'Partenza.Enabled = False
        'Fine.Enabled = False
        'SelezioneGara.Enabled = True
        'Partenza = 0
        'Fine = 5000
    'End If
End Sub
