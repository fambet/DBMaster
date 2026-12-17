Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database
Option Explicit
Private Sub Cerca_Click()
    On Error GoTo Error_Cerca_Click
    Dim db As Object
    Dim RcsMiglioriPunteggi As Object
    Dim i As Integer
    Dim x As Integer
    Dim SessoTemp As String
    Dim CatTemp As Integer
    Dim OriTemp As Integer
    Dim PunteggioTemp As Integer
    'Dim locUltimaDataLocalita As ultimadatalocalita
    'Dim UltimaLocalitaPar As String
    'Dim QdfStorico As Object
    'Dim RcsStorico As Object

    Set db = CurrentDb()
    'Set QdfStorico = db.QueryDefs("QryUltimaGaraStagione")
    'QdfStorico.Parameters("[Forms]![ClassificheStagionali]![Stagione]") = [Forms]![ClassificheStagionali]![Stagione]
    'Set RcsStorico = QdfStorico.OpenRecordset()
    'Me.UltimaData = RcsStorico!DataGara
    'Me.UltimaManifestazione = RcsStorico!Località
    Me.UltimaData = UltimaDataStagione 'locUltimaDataLocalita.UltimaDataStagione
    db.Execute "Delete * from MiglioriPunteggi"
    DoCmd.SetWarnings False
    DoCmd.OpenQuery "QcmdAccodaMiglioriPunteggi"
    Set RcsMiglioriPunteggi = db.OpenRecordset("QryMiglioriPunteggi")
    Do Until RcsMiglioriPunteggi.EOF
        i = 0
        x = 0
        PunteggioTemp = 9999
        SessoTemp = RcsMiglioriPunteggi!Sesso
        CatTemp = RcsMiglioriPunteggi!Categoria
        Do While SessoTemp = RcsMiglioriPunteggi!Sesso And CatTemp = RcsMiglioriPunteggi!Categoria
            i = i + 1
            If RcsMiglioriPunteggi!TotPunti < PunteggioTemp Then
                x = i
            ElseIf RcsMiglioriPunteggi!Ori < OriTemp Then
                x = i
            End If
            PunteggioTemp = RcsMiglioriPunteggi!TotPunti
            OriTemp = RcsMiglioriPunteggi!Ori
            RcsMiglioriPunteggi.Edit
            RcsMiglioriPunteggi!Piazzamento = x
            RcsMiglioriPunteggi.Update
            RcsMiglioriPunteggi.MoveNext
            If RcsMiglioriPunteggi.EOF Then
                Exit Do
            End If
        Loop
    Loop
    Call AggSrptClassificaIndividuale
    Dim DocName As String
    DocName = "ClassificaIndividuale"
    DoCmd.OpenReport DocName, A_PREVIEW
Exit_Cerca_Click:
    DoCmd.SetWarnings True
    Set db = Nothing
    Exit Sub
Error_Cerca_Click:
    DoCmd.Echo True
    MsgBox Err.Description
    Resume Exit_Cerca_Click
End Sub

Private Sub ClassificaDettaglio_Click()
    On Error GoTo Error_ClassificaDettaglio_Click
    Dim risposta As Integer
    DoCmd.SetWarnings False
    Me.Assoluta = 1
    'Risposta = MsgBox("Prima della stampa vuoi effetture l'elaborazione della classifica?", vbQuestion + vbYesNo + vbDefaultButton2, "Elaborazione Classifica")
    'If Risposta = vbYes Then
        'Me.AggiornaClassifica = True
    'Else
        'Me.AggiornaClassifica = False
    'End If
    Call DatiInfo
    'If Me.AggiornaClassifica Then
        'risposta = ClassificaIndividuale()
        risposta = ClassificaAssoluta()
    'End If
    If risposta <> -1 Then
        Dim DocName As String
        DocName = "ClassificaIndividualeAss"
        DoCmd.OpenReport DocName, A_PREVIEW
    End If
Exit_ClassificaDettaglio_Click:
    DoCmd.SetWarnings True
    Exit Sub
Error_ClassificaDettaglio_Click:
    DoCmd.Echo True
    MsgBox Err.Description
    Resume Exit_ClassificaDettaglio_Click
End Sub
Private Sub ClassificaDettaglio_Click_old()
    On Error GoTo Error_ClassificaDettaglio_Click
    Dim risposta As Integer
    risposta = MsgBox("Prima della stampa vuoi effetture l'elaborazione della classifica?", vbQuestion + vbYesNo + vbDefaultButton2, "Elaborazione Classifica")
    If risposta = vbYes Then
        Me.AggiornaClassifica = True
    Else
        Me.AggiornaClassifica = False
    End If
    Call DatiInfo
    If Me.AggiornaClassifica Then
        risposta = ClassificaIndividuale()
    End If
    If risposta <> -1 Then
        Call AggSrptClassificaIndividuale
        Dim DocName As String
        DocName = "ClassificaIndiDett"
        DoCmd.OpenReport DocName, A_PREVIEW
    End If
Exit_ClassificaDettaglio_Click:
    DoCmd.SetWarnings True
    Exit Sub
Error_ClassificaDettaglio_Click:
    DoCmd.Echo True
    MsgBox Err.Description
    Resume Exit_ClassificaDettaglio_Click
End Sub
Private Sub ClassificaSintesi_Click()
    On Error GoTo Error_ClassificaSintesi_Click
    Dim risposta As Integer
    Dim TitoloRiga1 As String
    Dim TitoloRiga2 As String

    DoCmd.SetWarnings False
    Me.Assoluta = 0
    'Risposta = MsgBox("Prima della stampa vuoi effetture l'elaborazione della classifica?", vbQuestion + vbYesNo + vbDefaultButton2, "Elaborazione Classifica")
    'If Risposta = vbYes Then
        'Me.AggiornaClassifica = True
    'Else
        'Me.AggiornaClassifica = False
    'End If
    Call DatiInfo
    'If Me.AggiornaClassifica Then
        risposta = ClassificaIndividuale()
    'End If
    If risposta <> -1 Then
        Dim DocName As String
        DocName = "ClassificaIndividuale"
        DoCmd.OpenReport DocName, A_PREVIEW
    End If
    'TitoloRiga1 = " -- CLASSIFICA INDIVIDUALE - CAMPIONATO " & Format(TipoCampionato.Column(1), ">") & " --"
    'TitoloRiga2 = " ___STAGIONE " & (DLookup("Stagione", "Stagione")) - 1 & "/" & DLookup("Stagione", "Stagione") & "___"
    'Call ClassificaIndividualetxt(TitoloRiga1, TitoloRiga2)
Exit_ClassificaSintesi_Click:
    On Error Resume Next
    'CurrentDb.Execute "Delete * from ClassificaIndividuale_MiglioriPunteggi_Finale"
    'CurrentDb.Execute "Delete * from ClassificaIndividuale"
    CurrentDb.Execute "Delete * from ClassificaIndividualefiltro"
    DoCmd.SetWarnings True
    Exit Sub
Error_ClassificaSintesi_Click:
    DoCmd.Echo True
    MsgBox Err.Description
    Resume Exit_ClassificaSintesi_Click
End Sub
Private Sub Comando0_Click()
    DoCmd.OpenForm "Classificaindividuale_Mod", acFormDS, , , , , Me.Name
End Sub
Private Sub Form_Close()
    Call ChiudiMaschera(Me.OpenArgs, Me.Name)
End Sub

Private Sub Form_Open(Cancel As Integer)
    Stagione = DLookup("Stagione", "Stagione")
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
Function ClassificaIndividuale_old()
    Dim db As Object
    Dim RcsMiglioriPunteggi As Object
    Dim i As Integer
    Dim x As Integer
    Dim SessoTemp As String
    Dim CatTemp As Integer
    Dim PunteggioTemp As Double
    Dim OriTemp As Integer

    Set db = CurrentDb()
    If Not IsNull(Me.UltimaData) Then
        db.Execute "Delete * from MiglioriPunteggi"
        DoCmd.SetWarnings False
        DoCmd.OpenQuery "QcmdAccodaMiglioriPunteggi"
        Set RcsMiglioriPunteggi = db.OpenRecordset("QryMiglioriPunteggi")
        Do Until RcsMiglioriPunteggi.EOF
            i = 0
            x = 0
            PunteggioTemp = 99999999
            SessoTemp = RcsMiglioriPunteggi!Sesso
            CatTemp = RcsMiglioriPunteggi!Categoria
            Do While SessoTemp = RcsMiglioriPunteggi!Sesso And CatTemp = RcsMiglioriPunteggi!Categoria
                i = i + 1
                If RcsMiglioriPunteggi!TotPunti < PunteggioTemp Then
                    x = i
                ElseIf RcsMiglioriPunteggi!Ori < OriTemp Then
                    x = i
                End If
                PunteggioTemp = RcsMiglioriPunteggi!TotPunti
                OriTemp = RcsMiglioriPunteggi!Ori
                RcsMiglioriPunteggi.Edit
                RcsMiglioriPunteggi!Piazzamento = x
                RcsMiglioriPunteggi.Update
                RcsMiglioriPunteggi.MoveNext
                If RcsMiglioriPunteggi.EOF Then
                    Exit Do
                End If
            Loop
        Loop
    Else
        MsgBox "NESSUN RECORD DA STAMPARE!!!!" & vbCrLf & vbCrLf & "Verificare i parametri di selezione", vbExclamation, "Nessun record selezionato"
        ClassificaIndividuale = -1
    End If
End Function
Function ClassificaIndividuale()
    Dim db As Object
    Dim qdfClassifica As Object
    Dim rcsClassifica As Object
    Dim i As Integer
    Dim x As Integer
    Dim k As Integer
    Dim SessoTemp As String
    Dim CatTemp As Integer
    Dim PunteggioTemp As Double
    Dim OriTemp As Integer
    Dim TotGareValideTemp As Integer

    Set db = CurrentDb()
    db.Execute "Delete * from ClassificaIndividuale_MiglioriPunteggi"
    db.Execute "Delete * from ClassificaIndividuale_MiglioriPunteggi_Finale"
    db.Execute "Delete * from ClassificaIndividuale"
    DoCmd.OpenQuery "cmdAggIdGaraMeetingIscrizioni"
    If Not IsNull(Me.UltimaData) Then
        DoCmd.SetWarnings False
        For k = 1 To Forms!ClassificheStagionali!NumGare
            db.Execute "Delete * from ClassificaIndividualeFiltro"
            DoCmd.OpenQuery "cmdClassificaIndividuale_filtro"
            Set qdfClassifica = db.QueryDefs("cmdClassificaIndividuale_MiglioriPunteggi")
            qdfClassifica.Parameters("ImpNumGara") = k
            qdfClassifica.Execute
        Next k
        DoCmd.OpenQuery "cmdaccodaClassificaIndividuale_Finale"
        If CInt(Forms!ClassificheStagionali!FiltroNumGare) > Forms!ClassificheStagionali!NumGare Then
            Call IntegrazioneGare
        End If
        DoCmd.OpenQuery "cmdClassificaIndividualePunti"
        Set rcsClassifica = db.OpenRecordset("qryClassificaIndividuale")
        Do Until rcsClassifica.EOF
            i = 0
            x = 0
            PunteggioTemp = 99999999
            SessoTemp = rcsClassifica!Sesso
            CatTemp = rcsClassifica!Categoria
            TotGareValideTemp = 1000
            Do While SessoTemp = rcsClassifica!Sesso And CatTemp = rcsClassifica!Categoria
                i = i + 1
                If rcsClassifica!TotaleGareValide < TotGareValideTemp Then
                    x = i
                ElseIf rcsClassifica!Punti < PunteggioTemp Then
                    x = i
                ElseIf rcsClassifica!Ori < OriTemp Then
                    x = i
                End If
                PunteggioTemp = rcsClassifica!Punti
                OriTemp = rcsClassifica!Ori
                TotGareValideTemp = rcsClassifica!TotaleGareValide
                rcsClassifica.Edit
                rcsClassifica!Piazzamento = x
                rcsClassifica.Update
                rcsClassifica.MoveNext
                If rcsClassifica.EOF Then
                    Exit Do
                End If
            Loop
        Loop
        'Set rcsClassifica = db.OpenRecordset("qryClassificaIndividualeAssoluta")
        'Do Until rcsClassifica.EOF
            'I = 0
            'X = 0
            'PunteggioTemp = 99999999
            'SessoTemp = rcsClassifica!Sesso
            'Do While SessoTemp = rcsClassifica!Sesso
                'I = I + 1
                'If rcsClassifica!Punti < PunteggioTemp Then
                    'X = I
                'ElseIf rcsClassifica!Ori < OriTemp Then
                    'X = I
                'End If
                'PunteggioTemp = rcsClassifica!Punti
                'OriTemp = rcsClassifica!Ori
                'rcsClassifica.Edit
                'rcsClassifica!PiazzamentoAss = X
                'rcsClassifica.Update
                'rcsClassifica.MoveNext
                'If rcsClassifica.EOF Then
                    'Exit Do
                'End If
            'Loop
        'Loop
    Else
        MsgBox "NESSUN RECORD DA STAMPARE!!!!" & vbCrLf & vbCrLf & "Verificare i parametri di selezione", vbExclamation, "Nessun record selezionato"
        ClassificaIndividuale = -1
    End If
    db.Execute "Delete * from ClassificaIndividuale_MiglioriPunteggi"
End Function
Function ClassificaAssoluta()
    Dim db As Object
    Dim qdfClassifica As Object
    Dim rcsClassifica As Object
    Dim i As Integer
    Dim x As Integer
    Dim k As Integer
    Dim SessoTemp As String
    Dim CatTemp As Integer
    Dim PunteggioTemp As Double
    Dim OriTemp As Integer
    Dim TotGareValideTemp As Integer
    Dim Test As Integer

    Test = 0
    Set db = CurrentDb()
    db.Execute "Delete * from ClassificaIndividuale_MiglioriPunteggi"
    db.Execute "Delete * from ClassificaIndividuale_MiglioriPunteggi_Finale"
    db.Execute "Delete * from ClassificaIndividuale"
    DoCmd.OpenQuery "cmdAggIdGaraMeetingIscrizioni"
    If Not IsNull(Me.UltimaData) Then
        DoCmd.SetWarnings False
        For k = 1 To Forms!ClassificheStagionali!NumGareObbligatorie
            db.Execute "Delete * from ClassificaIndividualeFiltro"
            DoCmd.OpenQuery "cmdClassificaAssoluta_filtro"
            Set qdfClassifica = db.QueryDefs("cmdClassificaIndividuale_MiglioriPunteggi")
            qdfClassifica.Parameters("ImpNumGara") = k
            qdfClassifica.Execute
        Next k
        DoCmd.OpenQuery "cmdaccodaClassificaIndividuale_Finale_ProveObblig" 'solo chi ha partecipato al numero di prove obbligatorie
        DoCmd.OpenQuery "cmdClassificaIndividualePunti"
        Set rcsClassifica = db.OpenRecordset("qryClassificaIndividualeAssoluta")
        Do Until rcsClassifica.EOF
            i = 0
            x = 0
            PunteggioTemp = 99999999
            SessoTemp = rcsClassifica!Sesso
            Do While SessoTemp = rcsClassifica!Sesso
                i = i + 1
                If rcsClassifica!Punti < PunteggioTemp Then
                    x = i
                ElseIf rcsClassifica!Ori < OriTemp Then
                    x = i
                End If
                PunteggioTemp = rcsClassifica!Punti
                OriTemp = rcsClassifica!Ori
                rcsClassifica.Edit
                rcsClassifica!PiazzamentoAss = x
                rcsClassifica.Update
                rcsClassifica.MoveNext
                If rcsClassifica.EOF Then
                    Exit Do
                End If
            Loop
        Loop
    Else
        MsgBox "NESSUN RECORD DA STAMPARE!!!!" & vbCrLf & vbCrLf & "Verificare i parametri di selezione", vbExclamation, "Nessun record selezionato"
        ClassificaIndividuale = -1
    End If
    db.Execute "Delete * from ClassificaIndividuale_MiglioriPunteggi"
End Function
Sub DatiInfo()
    Dim db As Object
    Dim QdfStorico As Object
    Dim RcsStorico As Object

    Set db = CurrentDb()
    Set QdfStorico = db.QueryDefs("QryUltimaGaraStagione")
    'QdfStorico.Parameters("[Forms]![ClassificheStagionali]![Stagione]") = [Forms]![ClassificheStagionali]![Stagione]
    Set RcsStorico = QdfStorico.OpenRecordset()
    If Not RcsStorico.EOF Then
        Me.UltimaData = RcsStorico!DataGara
        Me.UltimaManifestazione = RcsStorico!Località
    Else
        Me.UltimaData = Null
    End If
    RcsStorico.Close
End Sub
Sub IntegrazioneGare()
    Dim k As Integer
    Dim qdfClassifica As Object
    For k = Forms!ClassificheStagionali!NumGare + 1 To Forms!ClassificheStagionali!FiltroNumGare
        CurrentDb.Execute "Delete * from ClassificaIndividualeFiltro"
        DoCmd.OpenQuery "cmdClassificaIndividuale_filtro_GareAggiuntive"
        Set qdfClassifica = CurrentDb.QueryDefs("cmdClassificaIndividuale_MiglioriPunteggi_GareAggiuntive")
        qdfClassifica.Parameters("ImpNumGara") = k
        qdfClassifica.Execute
    Next k
End Sub

Private Sub NumGare_AfterUpdate()
    If Me.NumGareObbligatorie = 0 Then
        Me.NumGareObbligatorie = Me.NumGare
    End If
    Me.FiltroNumGare = Me.NumGare
End Sub
