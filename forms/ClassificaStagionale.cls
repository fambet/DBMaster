Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database   'Utilizza il tipo di ordinamento del database per i confronti fra stringhe
Option Explicit   ' obbligo di dichiarare le variabili (revisione fase 2, 16/12/2026)

Private Sub Cerca_Click()
    Dim risposta As Integer
    Dim TitoloRiga1 As String
    Dim TitoloRiga2 As String
    Call DatiInfo
    risposta = ClassificaStagionaleSocietà()
    'If Me.ClassificaFinale Then
        'TitoloRiga1 = " -- CLASSIFICA FINALE - CAMPIONATO " & Format(TipoCampionato.Column(1), ">") & " --"
    'Else
        'TitoloRiga1 = " -- CLASSIFICA PROVVISORIA - CAMPIONATO " & Format(TipoCampionato.Column(1), ">") & " --"
    'End If
    'TitoloRiga2 = " ___STAGIONE " & (DLookup("Stagione", "Stagione")) - 1 & "/" & DLookup("Stagione", "Stagione") & "___"
    'risposta = ClassificaStagionaleHtml(TitoloRiga1, TitoloRiga2)
    'risposta = ClassificaStagionaleSocietàTxt(TitoloRiga1, TitoloRiga2)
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
    DoCmd.SetWarnings False
    If Not IsNull(Me.OpenArgs) Then
        DoCmd.OpenForm (Me.OpenArgs), , , , , , Me.Name
    Else
        DoCmd.OpenForm "Inizio"
    End If
    DoCmd.SetWarnings True
End Sub
Sub DatiInfo()
    Dim db As Object
    Dim QdfStorico As Object
    Dim RcsStorico As Object

    Set db = CurrentDb()
    Set QdfStorico = db.QueryDefs("QryUltimaGaraStagione")
    'QdfStorico.Parameters("[Forms]![ClassificheStagionali]![Stagione]") = [Forms]![Inizio]![Stagione]
    Set RcsStorico = QdfStorico.OpenRecordset()
    If Not RcsStorico.EOF Then
        Me.UltimaData = RcsStorico!DataGara
        Me.UltimaManifestazione = RcsStorico!Località
    Else
        Me.UltimaData = Null
    End If
    RcsStorico.Close
End Sub

Private Sub StagionaleAgonisti_Click()
    Dim risposta As Variant
    Call DatiInfo
    risposta = ClassificaStagionaleSocietà_Agonisti()
End Sub
