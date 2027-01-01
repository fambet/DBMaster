Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database   'Utilizza il tipo di ordinamento del database per i confronti fra stringhe
Option Explicit   ' obbligo di dichiarare le variabili (revisione fase 2, 16/12/2026)
Sub SceltaGareTutte()
    Dim IntIndice As Variant
    For IntIndice = 1 To SceltaGara.ListCount - 1
        SceltaGara.Selected(IntIndice) = True
    Next
End Sub
Sub SceltaGareTurnoCorrente()
    Dim IntIndice As Variant
    Call SceltaGareReset
    For IntIndice = 1 To SceltaGara.ListCount - 1
        If SceltaGara.Column(0, IntIndice) = CInt(Forms!ImpostaLocalitàMeeting!Turno) Then
            SceltaGara.Selected(IntIndice) = True
        End If
    Next
End Sub
Sub SceltaGareSelezione()
    Call SceltaGareReset
End Sub
Sub SceltaGareReset()
    Dim IntIndice As Variant
    For IntIndice = 1 To SceltaGara.ListCount - 1
        SceltaGara.Selected(IntIndice) = False
    Next
    Me.Refresh
End Sub
Sub CompilaTabellaStampaProgramma()
    Dim rcsSelgare As Object
    Set rcsSelgare = CreateObject("ADODB.Recordset")   ' late binding (era: As New ADODB.Recordset)
    Dim VarTabella As Variant
    CurrentDb.Execute "Delete * From StampaProgramma"
    rcsSelgare.Open "StampaProgramma", CurrentProject.Connection, adOpenKeyset, adLockOptimistic
    If SceltaGara.ItemsSelected.Count > 0 Then
        For Each VarTabella In SceltaGara.ItemsSelected
            rcsSelgare.AddNew
            rcsSelgare!IdGaraLocalità = SceltaGara.Column(2, VarTabella)
            rcsSelgare.Update
        Next
    End If
End Sub
Private Sub ColonnaCorsia_AfterUpdate()
    'If ColonnaCorsia = 1 Then
    '    NumPartenti.Enabled = True
    '    NumCorsie.Enabled = True
    '    NumCorsie.SetFocus
    'Else
    '    NumPartenti.Enabled = False
    '    NumCorsie.Enabled = False
    'End If
End Sub
Private Sub Copertina_AfterUpdate()
    If Copertina = 2 Then
        Riepilogo = 2
        Riepilogo.Enabled = False
    Else
        Riepilogo.Enabled = True
    End If
    Dim rcsLocalità As Object
    Set rcsLocalità = CurrentDb.OpenRecordset("Località")
    rcsLocalità.FindFirst ("IdLocalità = " & Forms!ImpostaLocalitàMeeting!CercaLocalità)
    rcsLocalità.Edit
    rcsLocalità!OrdinamentoTempi = Me.OrdinamentoTempi
    rcsLocalità.Update
    rcsLocalità.Close
End Sub

Private Sub ElaboraBatterie_AfterUpdate()
    If Me.ElaboraBatterie Then Me.ColonnaCorsia = True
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
    On Error Resume Next
    LocalitàTxt = Forms!ImpostaLocalitàMeeting!CercaLocalità.Column(1)
    Me.OrdinamentoTempi = Forms!ImpostaLocalitàMeeting!OrdinamentoTempi
End Sub

Private Sub Form_Close()
    On Error Resume Next
    'Dim rcsLocalità As Object
    'Set rcsLocalità = CurrentDb.OpenRecordset("Località")
    'rcsLocalità.FindFirst ("IdLocalità = " & Forms!ImpostaLocalitàMeeting!CercaLocalità)
    'rcsLocalità.Edit
    'rcsLocalità!OrdinamentoTempi = Me.OrdinamentoTempi
    'rcsLocalità!Riepilogo = Me.Riepilogo
    'rcsLocalità.Update
    'rcsLocalità.Close
    DoCmd.SetWarnings False
    If Not IsNull(Me.OpenArgs) Then
        DoCmd.OpenForm (Me.OpenArgs)
    Else
        DoCmd.OpenForm "Inizio"
    End If
    DoCmd.SetWarnings True
End Sub

Private Sub Form_Current()
    'SceltaGaraTxt = SceltaGara
    Call SceltaGareTutte
    Me.SceltaGara.Enabled = False
    Me.Stampa.SetFocus
End Sub
Private Sub OrdinamentoStandard_Click()
    Me.OrdinamentoTempi = 1
    Me.Copertina = 1
    Me.Riepilogo = 1
    Me.TipoStampa = 1
    Me.flagAggTempiBatterie = False
    Me.StaffetteSenzaDettagli = False
    Me.ColonnaCorsia = False
    Me.ElaboraBatterie = False
    Forms!ImpostaLocalitàMeeting!OrdinamentoTempi = Me.OrdinamentoTempi
    Forms!ImpostaLocalitàMeeting!Riepilogo = Me.Riepilogo
    Call Form_Current
End Sub

Private Sub OrdinamentoTempi_AfterUpdate()
    If Me.OrdinamentoTempi < 3 Then
        Forms!ImpostaLocalitàMeeting!OrdinamentoTempi = Me.OrdinamentoTempi
    End If
End Sub

Private Sub SceltaGara_AfterUpdate()
On Error GoTo Err_SceltaGara_Click
    If IsNull(SceltaGara) Then
        SceltaGara = "*"
    End If
    'SceltaGaraTxt = SceltaGara   ' rimossa in revisione: variabile mai usata altrove
Exit_SceltaGara_Click:
    Exit Sub

Err_SceltaGara_Click:
    GestisciErrore "SceltaGara_AfterUpdate"   ' revisione: messaggio + registro + ripristino avvisi (era: MsgBox Error$)
    Resume Exit_SceltaGara_Click
End Sub

Private Sub SceltaSocietà_AfterUpdate()
    If IsNull(SceltaSocietà) Then
        SceltaSocietà = "*"
    End If
End Sub

Private Sub SceltaSocietà_NotInList(NewData As String, Response As Integer)
    DoCmd.CancelEvent
    Response = acDataErrContinue
    DoCmd.OpenForm "SceltaSocietà", , , "Società Like '*" & NewData & "*'", , , Me.Name & ";" & "SceltaSocietà"
End Sub

Private Sub Stampa_Click()
On Error GoTo Err_Stampa_Click
    Dim risposta As Integer
    Dim sqlCrono As String
    Dim cmdAggiornaCrono As String
    Dim cmdAggiornaCronoStaffette As String

    'DoCmd.Echo False
    DoCmd.SetWarnings False
    DoCmd.OpenQuery "CmdResetStaffetteAssenti"
    Call CompilaTabellaStampaProgramma
    Call AggStaffetteRigaAtleti
 '--------------------------------------------
    If Me.ElaboraBatterie Then
        Call ResetBatterie
        Call ResetBatterieStaffette
    End If

    If Me.OrdinamentoTempi = 1 Then
        risposta = ClassificaProgrammaGare("Desc")
    ElseIf Me.OrdinamentoTempi = 2 Then
        risposta = ClassificaProgrammaGare("")
    Else
        risposta = ClassificaProgrammaGare("Alfa")
    End If
  '------------------------------------------------
    If Me.ElaboraBatterie Then
        Beep
        risposta = MsgBox("ATTENZIONE" & vbCrLf & vbCrLf & "E' stata richiesta l'elaborazione delle batterie, se non sono state selezionate tutte le gare di un turno valorizzare correttamente il cronologico di partenza" & vbCrLf & "Vuoi proseguire", vbYesNo + vbDefaultButton1 + vbQuestion, "Controllare cronologico di partenza")
        If risposta = vbNo Then
            Exit Sub
        End If

        sqlCrono = "SELECT GareLocalità.Turno, GareLocalità.GaraNum, IIf(Distanze!Decrescente,SerieCronoAppoggio!Batteria,-SerieCronoAppoggio!Batteria) AS BatteriaOrdine, SerieCronoAppoggio.SerieCrono " & _
           "FROM LocalitàTurni INNER JOIN (Distanze INNER JOIN (GareLocalità INNER JOIN SerieCronoAppoggio ON GareLocalità.IdGaraLocalità = SerieCronoAppoggio.IdGaraLocalità) ON Distanze.IdGara = GareLocalità.IdGara) ON (LocalitàTurni.Turno = GareLocalità.Turno) AND (LocalitàTurni.IdLocalità = GareLocalità.IdLocalità) " & _
           "WHERE SerieCronoAppoggio!Batteria <> 0 AND GareLocalità.IdLocalità = " & Forms!LocalitàDati!IdLocalità & _
           " ORDER BY GareLocalità.Turno, GareLocalità.GaraNum, IIf(Distanze!Decrescente,SerieCronoAppoggio!Batteria,-SerieCronoAppoggio!Batteria)"
'        sqlCrono = "SELECT GareLocalità.Turno, GareLocalità.GaraNum, IIf(Distanze!Decrescente,SerieCronoAppoggio!Batteria,-SerieCronoAppoggio!Batteria) AS BatteriaOrdine, SerieCronoAppoggio.SerieCrono " & _
'           "FROM LocalitàTurni INNER JOIN (Distanze INNER JOIN (GareLocalità INNER JOIN SerieCronoAppoggio ON GareLocalità.IdGaraLocalità = SerieCronoAppoggio.IdGaraLocalità) ON Distanze.IdGara = GareLocalità.IdGara) ON (LocalitàTurni.Turno = GareLocalità.Turno) AND (LocalitàTurni.IdLocalità = GareLocalità.IdLocalità) " & _
'           "WHERE SerieCronoAppoggio!Batteria <> 0 AND GareLocalità.IdLocalità = " & Forms!LocalitàDati!IdLocalità & _
'           " ORDER BY GareLocalità.Turno, GareLocalità.GaraNum, SerieCronoAppoggio!Batteria"

        'Call ResetBatterie
        'Call ResetBatterieStaffette
        risposta = AssegnazioneCorsie()
        risposta = AssegnazioneCorsieStaffette()
        DoCmd.OpenQuery "cmdCreaSerieCronoAppoggio"
        Call SerieCrono(sqlCrono)
    End If
    If Me.Copertina = 1 Then
       risposta = CompilaProgrammaGare() 'costruisce elenco raggruppato gara per categoria per copertina programma gare
    End If
    'If SceltaGaraTxt = "*" Then
        'risposta = OrdinamentoIdGara()
        ''risposta = OrdinamentoIdGaraPerPG()
        'r'isposta = CompilaProgrammaGare()
        If StartList Then
            risposta = StartListTxt()
        End If
        If Riepilogo = 1 Then
            DoCmd.OpenQuery "MeetingConteggioAtletiFemmineTot"
            DoCmd.OpenQuery "MeetingConteggioAtletiMaschiTot"
            DoCmd.OpenQuery "MeetingConteggioAtletiFemmine"
            DoCmd.OpenQuery "MeetingConteggioAtletiMaschi"
            DoCmd.OpenQuery "MeetingConteggioGareFemmine"
            DoCmd.OpenQuery "MeetingConteggioGareMaschi"
            DoCmd.OpenQuery "ConteggioStaffetteF"
            DoCmd.OpenQuery "ConteggioStaffetteM"
            DoCmd.OpenQuery "ConteggioStaffetteZ"
        End If
    'End If
    Call AggTempiFineBatterie
    Dim DocName As String
    DocName = "MeetingStampaProgramma"
    DoCmd.OpenReport DocName, A_PREVIEW
Exit_Stampa_Click:
    DoCmd.Echo True
    DoCmd.SetWarnings True
    Exit Sub

Err_Stampa_Click:
    DoCmd.Echo True
    MsgBox Err.Description
    Resume Exit_Stampa_Click
End Sub

Private Sub TipoStampa_AfterUpdate()
    Select Case Me.TipoStampa
        Case 1
            Call SceltaGareTutte
            Me.SceltaGara.Enabled = False
        Case 2
            Call SceltaGareTurnoCorrente
            Me.SceltaGara.Enabled = False
        Case 3
            Call SceltaGareSelezione
            Me.SceltaGara.Enabled = True
    End Select
End Sub
