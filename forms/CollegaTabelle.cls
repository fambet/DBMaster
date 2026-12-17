Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

Private Sub btnFile_Click()
On Error GoTo Err_btnFile_Click
    Dim PercorsoFileRete As String

    PercorsoFileRete = ShowFolder(Me.hWnd)
    If PercorsoFileRete <> "" Then
       Me.NomeFileDati = PercorsoFileRete & "\" & Me.FileDatiOrigine
    End If
exit_btnFile_Click:
    Exit Sub
Err_btnFile_Click:
    GestisciErrore "btnFile_Click"   ' revisione: messaggio + registro + ripristino avvisi (era: MsgBox Err.Description)
    Resume exit_btnFile_Click
End Sub
Private Sub Esci_Click()
    DoCmd.Close
End Sub

Private Sub Form_Activate()
    Dim Percorso
    NomeFileDati = Forms!Parametri!percorsoRete
    Percorso = Split(Forms!Parametri!FileDati, ",")
    Me.FileDatiOrigine = Percorso(0)
    If Forms!Parametri!percorsoRete <> "" Then
        Me.NomeFileDati = Forms!Parametri!percorsoRete
    End If
End Sub
Private Sub Form_Close()
    Call ChiudiMaschera(Me.OpenArgs, Me.Name)
End Sub
Private Sub ImportaDati_Click()
    On Error GoTo Error_ImportaDati_Click
    Dim risposta As Integer
    Dim prechiamata As Integer
    DoCmd.Hourglass True
    Call CloseAllExcept("inizio", "parametri", "collegatabelle")
    If IsNull(Me.NomeFileDati) Then
        Beep
        risposta = MsgBox("Per il collegamento in rete è necessario iserire il nome del file dati ", vbCritical + vbOKOnly, "Inserire file dati")
        DoCmd.Hourglass False
        Exit Sub
    End If
    If Me.TabellePrechiamata Then
        prechiamata = 1
    Else
        prechiamata = 0
    End If
    If Not CollegaTabelle(Me.NomeFileDati, , prechiamata) Then
        DoCmd.Hourglass False
        Exit Sub
    End If
    SalvaConfigurazioneCollegamento Me.NomeFileDati, prechiamata
    Forms!Parametri.Requery
Exit_ImportaDati_Click:
    On Error Resume Next
    DoCmd.SetWarnings True
    DoCmd.Close acForm, "Collegatabelle"
    DoCmd.Hourglass False
    Exit Sub
Error_ImportaDati_Click:
    GestisciErrore "ImportaDati_Click"   ' revisione: messaggio + registro + ripristino avvisi (era: MsgBox Err.Description)
    GoTo Exit_ImportaDati_Click
Error_ImportazioneTabelle:
    GestisciErrore "ImportaDati_Click"   ' revisione: messaggio + registro + ripristino avvisi (era: MsgBox Err.Description)
    Resume Next
End Sub
Private Sub RipristinoFile_Click()
On Error GoTo Err_RipristinoFile_Click
    DoCmd.Hourglass True
    Call CloseAllExcept("inizio", "parametri", "collegatabelle")
    If Not CollegaTabelle() Then
        DoCmd.Hourglass False
        Exit Sub
    End If
    Me.NomeFileDati = ""
    SalvaConfigurazioneCollegamento "", 0
    Forms!Parametri.Requery
Exit_RipristinoFile_Click:
    On Error Resume Next
    DoCmd.Close acForm, "Collegatabelle"
    DoCmd.Hourglass False
    Exit Sub
Err_RipristinoFile_Click:
    GestisciErrore "RipristinoFile_Click"   ' revisione: messaggio + registro + ripristino avvisi (era: MsgBox Err.Description)
    Resume Exit_RipristinoFile_Click
End Sub
