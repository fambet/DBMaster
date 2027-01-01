Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

Private Sub Annulla_Click()
    DoCmd.Close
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
Private Sub Form_Close()
    DoCmd.SetWarnings False
    If Not IsNull(Me.OpenArgs) Then
        On Error GoTo Err_Form_Close
        Me.OpenArgs.SetFocus
    Else
        DoCmd.OpenForm "Inizio"
    End If
    DoCmd.SetWarnings True
Exit_Form_Close:
    Exit Sub
Err_Form_Close:
    DoCmd.OpenForm (Me.OpenArgs)
    Resume Next
End Sub

Private Sub Form_Open(Cancel As Integer)
    Stagione = DLookup("Stagione", "Stagione")
    Stagione.SetFocus
End Sub
Private Sub NuovaStagione_Click()
On Error GoTo Err_NuovaStagione_Click
    DoCmd.Hourglass True
    Dim risposta As Integer
    Dim sqlTxt As String
    Dim Percorso
    Dim percorsoDati As String
    Dim frm As Form
    Dim Comitato As String

    Percorso = Split(Forms!Parametri!FileDati, ",")
    percorsoDati = PercorsoDatabase & Percorso(0)
    Beep
    DoCmd.SetWarnings False
    risposta = MsgBox("Confermi la cancellazione dei dati correnti?" & vbCr & vbLf & "Premere 'OK' per confermare", vbExclamation + vbOKCancel + vbDefaultButton1, "Avviso cancellazione dati correnti")
    If risposta = vbOK Then
        CurrentDb.Execute "DELETE Località.* FROM Località;"
        ' 01/01/2027: con le manifestazioni si tolgono anche i carichi CSV delle iscrizioni.
        CarichiCancellaOrfani
        CurrentDb.Execute "DELETE MiglioriGareStoria.* FROM MigliorigareStoria;"
        CurrentDb.Execute "DELETE MiglioriTempi.* FROM MiglioriTempi;"
        AggiornaStagione (Stagione)
        sqlTxt = "UPDATE MeetingAtleti SET MeetingAtleti.CodSocietà = DLookUp('CodiceFittizio','DimCodici');"
        CurrentDb.Execute sqlTxt
        CurrentDb.Execute "DELETE MeetingAtleti.* FROM MeetingAtleti WHERE MeetingAtleti.TipoAtleta = ""A"""
        DoCmd.OpenQuery "cmdCancAtletiDoppi_SocietaFittizia"
    End If
    Comitato = Forms!inizio!Comitato
    CloseAllExcept ("ImpostaStagione")
    '------solo archivi fin - reset tabella società (ad eccezione delle società fittizie) e MeetingAtleti
    If Comitato = "Fin" Then
        Call InizioStagioneReset
    End If
    CloseAllExcept ("ImpostaStagione")
    DBEngine.CompactDatabase percorsoDati, PercorsoDatabase & "Temp.mdb"
    If Err.Number = 0 Then
        Kill percorsoDati
        Name PercorsoDatabase & "Temp.mdb" As percorsoDati
    End If
    risposta = ResetTabTemp()

Exit_NuovaStagione_Click:
    DoCmd.Hourglass False
    DoCmd.SetWarnings True
    Exit Sub
Err_NuovaStagione_Click:
    GestisciErrore "NuovaStagione_Click"   ' revisione: messaggio + registro + ripristino avvisi (era: MsgBox Err.Description)
    Resume Exit_NuovaStagione_Click
End Sub
Private Sub Stagione_AfterUpdate()
    Dim risposta As Integer
    If Stagione = "" Or Len(Stagione) < 4 Then
        Beep
        risposta = MsgBox("ATTENZIONE!!!" & vbCrLf & "Il valore inserito non è valido. Inserire un formato di anno a 4 cifre." & vbCr & vbLf & "Premere 'OK' per proseguire", vbExclamation + vbOKOnly, "Stagione non valida")
        Stagione.SetFocus
    End If
End Sub
Sub AggiornaStagione(Stagione)
    Dim db As Object
    Dim RcsStagione As Object
    Dim RcsCategorie As Object
    Dim Differenza As Integer
    Dim DbDati As String
    Dim DbStorico As String

    Set db = CurrentDb()
    Set RcsStagione = db.OpenRecordset("Stagione")
    Set RcsCategorie = db.OpenRecordset("SELECT Categorie.* FROM Categorie WHERE Categorie.AnnoNascita <> 0 ORDER BY Categorie.AnnoNascita;")
    Differenza = CInt(Stagione) - RcsCategorie!AnnoRif
    If Differenza > 0 Then
        RcsCategorie.MoveLast
        Do Until RcsCategorie.BOF
            RcsCategorie.Edit
            RcsCategorie!AnnoNascita = RcsCategorie!AnnoNascita + Differenza
            RcsCategorie!AnnoRif = RcsCategorie!AnnoRif + Differenza
            RcsCategorie.Update
            RcsCategorie.MovePrevious
        Loop
    ElseIf Differenza < 0 Then
        Do Until RcsCategorie.EOF
            RcsCategorie.Edit
            RcsCategorie!AnnoNascita = RcsCategorie!AnnoNascita + Differenza
            RcsCategorie!AnnoRif = RcsCategorie!AnnoRif + Differenza
            RcsCategorie.Update
            RcsCategorie.MoveNext
        Loop
    End If
    RcsStagione.Edit
    RcsStagione!Stagione = Stagione
    RcsStagione.Update
    RcsCategorie.Close
    RcsStagione.Close

    'DbDati = DLookup("NomeFileDati", "DimCodici")
    'DbStorico = DLookup("NomeFileStorico", "DimCodici")
    'DBEngine.CompactDatabase DbDati, PercorsoDatabase & "Temp.mdb"
    'If Err.Number = 0 Then
        'Kill DbDati
        'Name PercorsoDatabase & "Temp.mdb" As DbDati
    'End If
    'DBEngine.CompactDatabase DbStorico, PercorsoDatabase & "Temp.mdb"
    'If Err.Number = 0 Then
        'Kill DbStorico
        'Name PercorsoDatabase & "Temp.mdb" As DbStorico
    'End If
End Sub
