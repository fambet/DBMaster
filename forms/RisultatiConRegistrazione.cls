Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Option Compare Database   'Utilizza il tipo di ordinamento del database per i confronti fra stringhe
Dim RecMondiale As Single
Dim RecEu As Single
Dim RecIt As Single
Dim TLim As Single
Dim CategoriaTemp As String
Dim FiltroAtleta As Boolean
Dim mFiltroMancanti As Boolean
Dim mFiltroBatteria As Boolean
Dim RecManifestazione As Single
' revisione 17/12/2026 (rettifiche): tempo gara prima del salvataggio, letto in
' Form_BeforeUpdate e usato in Form_AfterUpdate per riconoscere una rettifica.
Private mTempoPrecedente As Double
' Colori delle caselle del tempo: normale e tempo rettificato dai giudici.
Private Const COLORE_TEMPO_NORMALE As Long = 16776960      ' azzurro, come nella maschera
Private Const COLORE_TEMPO_RETTIFICATO As Long = 33023     ' arancione

Sub LeggiRecordFin()
    On Error Resume Next
    Dim FineAnnoN As Integer
    Dim FineStagione As Integer

    CategoriaTemp = Me!PrimatoCat
    RecMondiale = Nz(DLookup("TempoRecord", "TempiRecordMondiali", "Gara = '" & Me.IdGara & "' And Sesso = '" & Me.Sesso & "'" & " And IdCategoria = '" & CategoriaTemp & "' And IdVasca =" & Me.IdVasca), 0)
    If RecMondiale = 0 And CategoriaTemp <> "20" Then RecMondiale = 10000
    RecEu = Nz(DLookup("TempoRecord", "TempiRecordEU", "Gara = '" & Me.IdGara & "' And Sesso = '" & Me.Sesso & "'" & " And IdCategoria = '" & CategoriaTemp & "' And IdVasca =" & Me.IdVasca), 0)
    If RecEu = 0 And CategoriaTemp <> "20" Then RecEu = 10000
    RecIt = Nz(DLookup("TempoRecord", "TempiRecordIT", "Gara = '" & Me.IdGara & "' And Sesso = '" & Me.Sesso & "'" & " And IdCategoria = '" & CategoriaTemp & "' And IdVasca =" & Me.IdVasca), 0)
    If RecIt = 0 And CategoriaTemp <> "20" Then RecIt = 10000
    TLim = DLookup("TempoLimite", "TempiLimite", "IdGara = " & Me.IdGara & " And Sesso = '" & Me.Sesso & "'" & " And IdCategoria = '" & CategoriaTemp & "'")
    On Error GoTo 0
    If CategoriaTemp <> "20" And CategoriaTemp <> "17" And Me.TempoGara > 0 Then
        If TempoGara <= RecMondiale Then
            Me!Primato = 3
            'Me!PrimatoCat = CategoriaTemp
            Me!PrimatoPrec = RecMondiale
            Me.DescPrimatoTxt.Visible = True
        ElseIf TempoGara <= RecEu Then
            If Me!Europea Then
                Me!Primato = 2
                'Me!PrimatoCat = CategoriaTemp
                Me!PrimatoPrec = RecEu
                Me.DescPrimatoTxt.Visible = True
            Else
                Me.DescPrimatoTxt.Visible = False
                Me!Primato = 0
                'Me!PrimatoCat = 0
                Me!PrimatoPrec = ""
            End If
        ElseIf TempoGara <= RecIt Then
            If Me!Nazione = "ITA" Then
                Me!Primato = 1
                'Me!PrimatoCat = CategoriaTemp
                Me!PrimatoPrec = RecIt
                Me.DescPrimatoTxt.Visible = True
            'ElseIf TLim >= TempoGara Then
                'Me!Primato = 20
                'Me.DescPrimatoTxt.Visible = True
            Else
                Me.DescPrimatoTxt.Visible = False
                Me!Primato = 0
                'Me!PrimatoCat = 0
                Me!PrimatoPrec = ""
            End If
        End If
    Else
        Me!Primato = 0
        'Me!PrimatoCat = 0
        Me!PrimatoPrec = ""
        Me.DescPrimatoTxt.Visible = False
    End If
End Sub
Sub VisualizzaRecordFin()
    If Forms!inizio!Comitato = "FIN" Then
        If TempoGara <= RecMondiale Then
            Me!Primato = 3
            'Me!PrimatoCat = CategoriaTemp
            Me!PrimatoPrec = RecMondiale
            Me.DescPrimatoTxt.Visible = True
        ElseIf TempoGara <= RecEu Then
            If Me!Europea Then
                Me!Primato = 2
                'Me!PrimatoCat = CategoriaTemp
                Me!PrimatoPrec = RecEu
                Me.DescPrimatoTxt.Visible = True
            Else
                Me.DescPrimatoTxt.Visible = False
                Me!Primato = 0
                'Me!PrimatoCat = 0
                Me!PrimatoPrec = 0
            End If
        ElseIf TempoGara <= RecIt Then
            If Me!Nazione = "ITA" Then
                Me!Primato = 1
                'Me!PrimatoCat = CategoriaTemp
                Me!PrimatoPrec = RecIt
                Me.DescPrimatoTxt.Visible = True
            'ElseIf TLim >= TempoGara Then
                'Me!Primato = 20
                'Me.DescPrimatoTxt.Visible = True
            Else
                Me.DescPrimatoTxt.Visible = False
                Me!Primato = 0
                'Me!PrimatoCat = 0
                Me!PrimatoPrec = 0
            End If
        Else
            Me.DescPrimatoTxt.Visible = False
            Me!Primato = 0
            'Me!PrimatoCat = 0
            Me!PrimatoPrec = 0
        End If
    End If
    'If Me!TipoPunteggio = 1 Then
        If Me!FlagPunteggio = True Then
            Dim db As Object
            Dim QdfPunteggio As Object
            Dim RcsPunteggio As Object
            Set db = CurrentDb()
            Set QdfPunteggio = db.QueryDefs("QryPunteggioTabellare")
            QdfPunteggio.Parameters("CategoriaImp") = Me.Categoria
            QdfPunteggio.Parameters("SessoImp") = Sesso
            QdfPunteggio.Parameters("GaraImp") = IdGara
            QdfPunteggio.Parameters("VascaImp") = Me.IdVasca
            Set RcsPunteggio = QdfPunteggio.OpenRecordset()
            If Not RcsPunteggio.EOF Then
                If RcsPunteggio!TempoBase > 0 Then
                    If Me.TipoCrono = "A" Then
                        Me!PuntiTab = Format((RcsPunteggio!TempoBase / Me.TempoGara) * 1000, "###0.00")
                    Else
                        Me!PuntiTab = Format((RcsPunteggio!TempoBase / (Me.TempoGara + 0.2)) * 1000, "###0.00")
                    End If
                Else
                    Me!PuntiTab = 1000#
                End If
                If Me!TipoPunteggio = 1 Then
                    If Me!FlagPunti And Me!FlagPunteggio = True And Me.GaraValida Then
                        Punteggio = Me!PuntiTab
                    Else
                        Punteggio = 0
                    End If
                End If
            Else
                Me!PuntiTab = 0
                Punteggio = 0
            End If
        End If
    'End If
End Sub

Private Sub AbilitaTabBatteria_AfterUpdate()
    If Me.AbilitaTabBatteria Then
        Me.Batteria.TabStop = True
        Me.Corsia.TabStop = True
        'Me.SerieCrono.TabStop = True
        'Me.ProgressivoCronologico.TabStop = True
        Me.Batteria.Enabled = True
        Me.Corsia.Enabled = True
        'Me.SerieCrono.Enabled = True
        'Me.ProgressivoCronologico.Enabled = True
    Else
        'Me.SerieCrono.TabStop = False
        Me.Batteria.TabStop = False
        Me.Corsia.TabStop = False
        'Me.ProgressivoCronologico.TabStop = False
        Me.Batteria.Enabled = False
        Me.Corsia.Enabled = False
        'Me.SerieCrono.Enabled = False
        'Me.ProgressivoCronologico.Enabled = False
    End If
End Sub

Private Sub Batteria_AfterUpdate()
    If Me.Batteria > 0 Then Me!GaraAssente = False
    DoCmd.RunCommand acCmdSaveRecord
End Sub

Private Sub Batteria_Enter()
    If Me.TempoGara = 0 And (Me.Batteria = 0 Or IsNull(Me.Batteria)) Then
        Dim rsUB As Object
        Set rsUB = CreateObject("ADODB.Recordset")   ' late binding (era: As New ADODB.Recordset)
        Dim cmdUB As Object
        Set cmdUB = CreateObject("ADODB.Command")   ' late binding (era: As New ADODB.Command)
        cmdUB.CommandText = "qryUltimaBatteria"
        cmdUB.ActiveConnection = CurrentProject.Connection
        cmdUB.CommandType = adCmdTable
        cmdUB.Parameters("[Forms]![ImpostaLocalitàMeeting]![CercaLocalità]") = Forms!ImpostaLocalitàMeeting!CercaLocalità
        cmdUB.Parameters("[forms]![ImpostaLocalitàMeeting]![Turno]") = Forms!ImpostaLocalitàMeeting!Turno
        rsUB.Open cmdUB
        'Me.Batteria.DefaultValue = rsUB!Batteria
        Me.Batteria = rsUB!Batteria
        Me.Batteria.Requery
        Set cmdUB = Nothing
        Set rsUB = Nothing
    End If
End Sub
Private Sub CentGTxt_AfterUpdate()
    If Not IsNull(CentGTxt) Then
        If mID$(CentGTxt, 1, 1) = "0" Then
            CentG = CInt(CentGTxt)
        Else
            If Len(CentGTxt) > 1 Then
                CentG = CInt(CentGTxt)
            Else
                CentG = CInt(CentGTxt) * 10
                CentGTxt = CentG
            End If
        End If
    Else
        CentGTxt = 0
        CentG = 0
    End If
End Sub
Private Sub CentGTxt_Exit(Cancel As Integer)
    TempoGara = MinG * 60 + SecG + CentG / 100
    If Me.IdGara Like "aus*" Then
        Punteggio = 0
        Punteggio2 = 0
        Me.PuntiTab = 0
        Me!PiazzamentoRegione = 0
        Me!PiazzamentoVeterani = 0
        Me!PiazzAss = 0
        If Forms!inizio!Comitato = "FIN" Then
            Me.DescPrimatoTxt.Visible = False
            Me!Primato = 0
            'Me!PrimatoCat = 0
            Me!PrimatoPrec = ""
        End If
    ElseIf TempoGara = 0 Then
        Punteggio = 0
        Punteggio2 = 0
        Me.PuntiTab = 0
        Piazzamento = 0
        Me!PiazzamentoRegione = 0
        Me!PiazzamentoVeterani = 0
        Me!PiazzAss = 0
        Me.DescPrimatoTxt.Visible = False
        If Forms!inizio!Comitato = "FIN" Then
            Me!Primato = 0
            'Me!PrimatoCat = 0
            Me!PrimatoPrec = ""
        End If
        If EsitoGara = 1 Then
            EsitoGara = 2
            Me!OraGara = "0000"
        End If
    ElseIf Me.EsitoGara <> 3 Then
        If Me!TempoIscrizione <> 0 Then
            If Abs(TempoGara - Me!TempoIscrizione) > Me!TempoIscrizione * 0.2 Then
                Beep
                MsgBox "Attenzione!!!." & vbCr & vbLf & "Verificare tempo inserito.", vbExclamation, "Verifica tempo Gara"
            End If
        End If
        If Forms!inizio!Comitato = "FIN" Then 'Visualizza record e calcolo punteggio tabellare
            If Not Me.IdGara Like "aus*" And Me!TipoAtleta = "M" Then
            'If Not Me.IdGara Like "aus*" And Me!TipoAtleta = "M" Then
                Call VisualizzaRecordFin
            Else
                Me.Punteggio = 0
                Me.Punteggio2 = 0
            End If
        End If
        EsitoGara = 1
        If Forms!LocalitàDati!GestioneRecord And Me!TipoAtleta = "M" Then
            Call VisualizzaRecordManifestazione
        End If
    End If
    DoCmd.RunCommand acCmdSaveRecord
    'DoCmd.DoMenuItem acFormBar, acRecordsMenu, acSaveRecord, , acMenuVer70
End Sub

Private Sub CercaAtletaNome_AfterUpdate()
    FiltroAtleta = True
    Me.Filter = "CodiceAtleta = '" & CercaAtletaNome & "'"
    Me.FilterOn = True
    CercaAtletaNome = ""
    SelezioneGara = 0
    CercaRegistrazione.Requery
    CercaRegistrazione.SetFocus
End Sub

Private Sub CercaBatteria_AfterUpdate()
    mFiltroBatteria = True
    Me.Filter = "Turno = " & Forms!ImpostaLocalitàMeeting!Turno & " and Batteria = " & CercaBatteria
    Me.FilterOn = True
    CercaBatteria = ""
    SelezioneGara = 0
    If Me.RecordsetClone.RecordCount > 0 Then
        CercaRegistrazione.Requery
        CercaRegistrazione.SetFocus
    Else
        mFiltroBatteria = False
        Me.Filter = "Turno = " & Forms!ImpostaLocalitàMeeting!Turno
        Me.FilterOn = True
        MsgBox "SERIE CRONOMETRICA NON TROVATA NEL TURNO IMPOSTATO", vbExclamation, "SERIE O BATTERIA NON TROVATA"
    End If
End Sub

Private Sub CercaRegistrazione_AfterUpdate()
On Error GoTo Err_CercaRegistrazione_AfterUpdate
    If CercaRegistrazione <> "" Then
        Dim CercaRegistrazioneTemp
        CercaRegistrazioneTemp = CercaRegistrazione
        'DoCmd.Echo False
        DoCmd.GoToRecord acActiveDataObject, , acFirst
        If FiltroAtleta Or mFiltroMancanti Or mFiltroBatteria Then
            FiltroAtleta = False
            mFiltroMancanti = False
            mFiltroBatteria = False
            Me.Filter = "Turno = " & Forms!ImpostaLocalitàMeeting!Turno
            Me.FilterOn = True
        End If
        If Me.RecordsetClone.RecordCount > 1 Then
            Me.RecordsetClone.FindFirst "[Registrazione] = " & CercaRegistrazioneTemp
            Me.Bookmark = Me.RecordsetClone.Bookmark
            Me.CercaRegistrazione = ""
        End If
    'Else
        'CercaRegistrazione = Registrazione
    End If
Exit_CercaRegistrazione_AfterUpdate:
    Exit Sub
Err_CercaRegistrazione_AfterUpdate:
    DoCmd.Echo True
    DoCmd.SetWarnings True
    MsgBox Err.Description
    GoTo Exit_CercaRegistrazione_AfterUpdate
End Sub

Private Sub Corsia_AfterUpdate()
    DoCmd.RunCommand acCmdSaveRecord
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
Private Sub EsitoGara_AfterUpdate()
    If EsitoGara <> 1 Then
        Me!Piazzamento = 0
        Me!PiazzamentoRegione = 0
        Me!PiazzamentoVeterani = 0
        Me!PiazzAss = 0
        If EsitoGara <> 3 Then
            OreG = 0
            MinG = 0
            SecG = 0
            CentG = 0
            CentGTxt = 0
            TempoGara = 0
            Me!OraGara = "0000"
        End If
        If Not Me.PiazzManuale Then
            Punteggio = 0
        End If
        If IsNull(Me!OraGara) Or Me!OraGara = "" Then
            Me!OraGara = Format(Now, "hhmm")
        End If
    Else
        Me.Squalifica = 0
    End If
    If EsitoGara = 2 Then
        DoCmd.SetWarnings False
        EseguiQuery "cmdCancPassaggiAssenti"
    End If
    If EsitoGara = 3 Then
        Me.Squalifica = 1
        Me.Squalifica.SetFocus
    Else
        Me.Squalifica = 0
    End If
    DoCmd.DoMenuItem acFormBar, acRecordsMenu, acSaveRecord, , acMenuVer70
End Sub

Private Sub FiltroMancanti_Click()
On Error GoTo Err_FiltroMancanti_Click

    Dim FiltroTemp As String
    If Me.DaInserire <> 0 Then
        'FiltroTemp = Me.Filter
        mFiltroMancanti = True
        If Not IsNull(Me.Filter) Then
            Me.Filter = Me.Filter & " and EsitoGara = 2 and Assente = false"
        Else
            Me.Filter = "EsitoGara = 2 and Assente = false"
        End If
    Else
        MsgBox "Tutti gli atleti sono stati inseriti", vbExclamation, "Nessun atleta da inserire"
        CercaRegistrazione.SetFocus
    End If
Exit_FiltroMancanti_Click:
    Exit Sub

Err_FiltroMancanti_Click:
    GestisciErrore "FiltroMancanti_Click"   ' revisione: messaggio + registro + ripristino avvisi (era: MsgBox Err.Description)
    Resume Exit_FiltroMancanti_Click
End Sub

Private Sub Form_Activate()
    'DoCmd.RunCommand acCmdSaveRecord
    CercaRegistrazione.SetFocus
    Forms!Risultaticonregistrazione!CercaRegistrazione.Requery
    If Not Forms!Risultaticonregistrazione!RitornoDaPassaggi Then
        Forms!Risultaticonregistrazione.Requery
        Forms!Risultaticonregistrazione!RitornoDaPassaggi = False
    End If
    LocalitàTxt = Forms!ImpostaLocalitàMeeting!CercaLocalità.Column(1) & " - T" & Forms!ImpostaLocalitàMeeting!Turno
    If Not Me.AbilitaTabBatteria Then
        If Forms!LocalitàDati!BatteriaInRisultati Then
            Me.Batteria.Enabled = True
            Me.Corsia.Enabled = True
            'Me.SerieCrono.Enabled = True
            'Me.ProgressivoCronologico.Enabled = True
        Else
            Me.Batteria.Enabled = False
            Me.Corsia.Enabled = False
            'Me.SerieCrono.Enabled = False
            'Me.ProgressivoCronologico.Enabled = False
        End If
    End If
End Sub
Private Sub Form_BeforeUpdate(Cancel As Integer)
    ' revisione 17/12/2026 (rettifiche): memorizzo il tempo com'era prima della
    ' modifica. OldValue e' disponibile solo qui, prima del salvataggio.
    On Error Resume Next
    mTempoPrecedente = Nz(Me!TempoGara.OldValue, 0)
End Sub

Private Sub Form_AfterUpdate()
    Dim db As Object
    Dim QdfResetRistampa As Object
    ' revisione 17/12/2026 (rettifiche): se un tempo gia' presente e' stato
    ' cambiato (non azzerato), lo segno come rettificato e riallineo l'ultimo
    ' passaggio. Escluse le gare Australiana, che hanno passaggi diversi.
    If mTempoPrecedente > 0 And Nz(Me!TempoGara, 0) > 0 Then
        If Not Nz(Me!IdGara, "") Like "aus*" Then
            RegistraRettifica Me!IdGaraLocalità, Me!CodiceAtleta, mTempoPrecedente, Nz(Me!TempoGara, 0)
        End If
    End If
    mTempoPrecedente = 0
    MostraStatoRettifica
    DoCmd.SetWarnings False
    Set db = CurrentDb()
    Set QdfResetRistampa = db.QueryDefs("QCmdResetRistampa")
    QdfResetRistampa.Parameters("GaraImp") = Me!IdGaraLocalità
    QdfResetRistampa.Execute
    QdfResetRistampa.Close
    DoCmd.SetWarnings True
    Me.Inseriti = DLookup("RisultatiInseriti", "QryRisultatiInseriti")
    Me.DaInserire = DLookup("Presenti", "QryRisultatiPresenti") - Me.Inseriti
End Sub
Private Sub Form_Close()
    DoCmd.SetWarnings False
    On Error Resume Next
    If Not IsNull(Me.OpenArgs) Then
        DoCmd.OpenForm (Me.OpenArgs), , , , , , Me.Name
    Else
        DoCmd.OpenForm "Inizio"
    End If
    DoCmd.SetWarnings True
End Sub
Private Sub Form_Current()
    If Forms!inizio!Comitato = "FIN" Then
        If Not Me!IdGara Like "aus*" Then
            Call LeggiRecordFin ' personalizzazione fin
        End If
    End If
    If Forms!LocalitàDati!GestioneRecord And Me!TipoAtleta = "M" Then
        Call LeggiRecordManifestazione
    End If
    If Me.PiazzManuale Then
        Me.Piazzamento.Locked = False
    End If
    If Me!IdGara Like "aus*" Then
        'LabelAustraliana.Visible = True
        'GaraAustraliana.Visible = True
        'LabelTIscrizione.Visible = False
        'Me.TempoIscrizioneTxt.Visible = False
        Me.PiazzManuale.TabStop = True
        Me.Piazzamento.TabStop = True
        Me.MinG.Enabled = False
        Me.SecG.Enabled = False
        Me.CentGTxt.Enabled = False
    Else
        'LabelAustraliana.Visible = False
        'GaraAustraliana.Visible = False
        'LabelTIscrizione.Visible = True
        'Me.TempoIscrizioneTxt.Visible = True
        Me.MinG.Enabled = True
        Me.SecG.Enabled = True
        Me.CentGTxt.Enabled = True
        Me.PiazzManuale.TabStop = False
        Me.Piazzamento.TabStop = False
    End If
    Me.Inseriti = DLookup("RisultatiInseriti", "QryRisultatiInseriti")
    Me.DaInserire = DLookup("Presenti", "QryRisultatiPresenti") - Me.Inseriti
    CercaRegistrazione.SetFocus
    CentGTxt = Format(CentG, "00")
    CercaRegistrazione = ""
    If FiltroAtleta Then
        Me.FiltroAttivo = "Filtro Atleta attivo"
        Me.FiltroAttivo.Visible = True
    ElseIf mFiltroMancanti Then
        Me.FiltroAttivo = "Filtro Atleti non inseriti attivo"
        Me.FiltroAttivo.Visible = True
    ElseIf mFiltroBatteria Then
        Me.FiltroAttivo = "Filtro Batteria attivo"
        Me.FiltroAttivo.Visible = True
    Else
        Me.FiltroAttivo.Visible = False
    End If
    MostraStatoRettifica   ' revisione 17/12/2026 (rettifiche)
End Sub

' revisione 17/12/2026 (rettifiche): caselle del tempo arancioni se il tempo
' e' stato rettificato; passando il mouse si vede il tempo del cronometro.
Private Sub MostraStatoRettifica()
    Dim testo As String, colore As Long
    On Error Resume Next
    If Me.NewRecord Then Exit Sub
    testo = DescrizioneRettifica(Nz(Me!IdGaraLocalità, 0), Nz(Me!CodiceAtleta, ""))
    colore = IIf(Len(testo) > 0, COLORE_TEMPO_RETTIFICATO, COLORE_TEMPO_NORMALE)
    Me.MinG.BackColor = colore: Me.MinG.ControlTipText = testo
    Me.SecG.BackColor = colore: Me.SecG.ControlTipText = testo
    Me.CentGTxt.BackColor = colore: Me.CentGTxt.ControlTipText = testo
End Sub
Private Sub Form_Open(Cancel As Integer)
    SelezioneGara = DLookup("IdGaraLocalità", "QGareLocalitàNoStaffette")
    SelezioneGara_AfterUpdate
    If Forms!LocalitàDati!risultatiWeb = 1 Then
        Me.risultatiWeb.Enabled = True
    End If
End Sub

Private Sub MinG_AfterUpdate()
    If IsNull(MinG) Then
        MinG = 0
    End If
End Sub

Private Sub Passaggi_Click()
On Error GoTo Err_Passaggi_Click

    Dim stDocName As String
    Dim stLinkCriteria As String

    stDocName = "Passaggi"
    DoCmd.OpenForm stDocName, , , stLinkCriteria

Exit_Passaggi_Click:
    Exit Sub

Err_Passaggi_Click:
    GestisciErrore "Passaggi_Click"   ' revisione: messaggio + registro + ripristino avvisi (era: MsgBox Err.Description)
    Resume Exit_Passaggi_Click
End Sub

Private Sub Piazzamento_AfterUpdate()
    If Me.Piazzamento > 0 Then
        Me.EsitoGara = 1
    End If
    Me.CercaRegistrazione.SetFocus
End Sub

Private Sub PiazzManuale_AfterUpdate()
    If Me.PiazzManuale Then
        Me.Piazzamento.Locked = False
        Me.Piazzamento.SetFocus
    Else
        Me.Piazzamento = 0
        Me.Punteggio = 0
        Me.Piazzamento.Locked = False
        If Me.TempoGara = 0 Then
            If EsitoGara = 1 Then
                EsitoGara = 2
            End If
        End If
        Me.CercaRegistrazione.SetFocus
    End If
End Sub

Private Sub SecG_AfterUpdate()
    If IsNull(SecG) Then
        SecG = 0
    End If
End Sub
Private Sub SelezioneGara_AfterUpdate()
On Error GoTo error_SelezioneGara_AfterUpdate
    DoCmd.Echo False
    mFiltroMancanti = False
    FiltroAtleta = False
    mFiltroBatteria = False
    If IsNull(Me.SelezioneGara) Then
        Me.SelezioneGara = 0
    End If
    If SelezioneGara > 0 Then
        Me.Filter = "IdGaraLocalità = " & SelezioneGara
    Else
        Me.Filter = "Turno = " & Forms!ImpostaLocalitàMeeting!Turno
    End If
    Me.FilterOn = True
    If SelezioneGara > 0 Then
        Me.SelezioneGara.SetFocus
        Me.CercaRegistrazione.SetFocus
    End If
    CercaRegistrazione.Requery
exit_SelezioneGara_AfterUpdate:
    DoCmd.Echo True
    Exit Sub
error_SelezioneGara_AfterUpdate:
    Resume exit_SelezioneGara_AfterUpdate
    'If SelezioneGara > 0 Then
        'Me.Filter = "IdGaraLocalità = " & SelezioneGara
    'Else
        'Me.Filter = "Turno = " & Forms!ImpostaLocalitàMeeting!Turno
    'End If
    'Me.FilterOn = True
    'CercaRegistrazione.Requery
    'CercaAtletaNome = ""
End Sub
Private Sub SelezioneGara_Enter()
    SelezioneGara.Requery
    SelezioneGara = Me!IdGaraLocalità
End Sub
Private Sub Stampa_Click()
On Error GoTo Err_Stampa_Click
    Dim rcsSelgare As Object
    Set rcsSelgare = CreateObject("ADODB.Recordset")   ' late binding (era: As New ADODB.Recordset)
    DoCmd.RunCommand acCmdSaveRecord
    CurrentDb.Execute "Delete * From StampaRisultati"
    Me.CercaRegistrazione.SetFocus
    Premiazioni = False
    rcsSelgare.Open "StampaRisultati", CurrentProject.Connection, adOpenKeyset, adLockOptimistic
    rcsSelgare.AddNew
    rcsSelgare!IdGaraLocalità = Me.IdGaraLocalità
    rcsSelgare.Update
    rcsSelgare.Close
    Call AggPuntiTabellari(1)
    DoCmd.SetWarnings False
    EseguiQuery "cmdResetPunteggi"
    If DCount("CodiceAtleta", "QryRisultati", "IdGaraLocalità = " & Me.IdGaraLocalità & " and Esitogara <> 2") = 0 Then
        Dim Messaggio As String
        If Me.risultatiWeb Then
            Call trasferisciRisultatiWeb(Me.StPassaggi)
        End If
        Beep
        Messaggio = "Nessun Risultato valido da stampare: inserire almeno un risultato ed il relativo tempo gara"
        MsgBox Messaggio
        Exit Sub
    End If
    'DoCmd.DoMenuItem acFormBar, acRecordsMenu, acSaveRecord, , acMenuVer70
    Dim risposta As Integer
    Dim RegistrazioneTemp As Integer
    Dim DocName As String
    DocName = "ReportRisultati"
    'If Not Me.Stampato Then
        risposta = StampaRisultati(Me.IdGaraLocalità, Me.Id)
        If Forms!LocalitàDati!coefficientePunti Then
            DoCmd.SetWarnings False
            CurrentDb.Execute "delete * from Coefficienti"
            EseguiQuery "cmdAccodaCoefficienti"
            EseguiQuery "QryCalcolaPunteggioCoefficientiMaster"
            EseguiQuery "QryCalcolaPunteggioCoefficientiAgonisti"
        End If
    'End If
    If Forms!LocalitàDati!GestioneRecord Then
        DoCmd.SetWarnings False
        EseguiQuery "cmdTempiRecordAggIdRecordInGare"
        EseguiQuery "cmdTempiRecordResetPrimatoInGare"
        EseguiQuery "cmdTempiRecordAggPrimatoInGare"
        EseguiQuery "cmdTempiRecordAggPrimatoInGareNuovi"
    End If
    StampaPassaggi = Me.StPassaggi
    Forms!ImpostaLocalitàMeeting!StampaIntestazione = Me.StIntestazione
    Forms!ImpostaLocalitàMeeting!SaltoPaginaSesso = Me.StSaltoPagSesso

    If Forms!LocalitàDati!LimiteGareClMSocieta <> 100 Then
        Call AzzeraPunteggiClassificaLimiteFisso 'azzera punteggi con limite classiffica fisso gara individuale e categoria
    ElseIf Forms!LocalitàDati!Percentualepunteggi <> 100 Then
        Call AzzeraPunteggiClassificaProporzionale 'azzera punteggi con limite classifica proporzionale gara individuale e categoria
    End If

    DoCmd.OpenReport DocName, A_PREVIEW
    If Me.risultatiWeb Then
        Call trasferisciRisultatiWeb(Me.StPassaggi)
    End If
Exit_Stampa_Click:
    Exit Sub
Err_Stampa_Click:
    DoCmd.Echo True
    DoCmd.SetWarnings True
    MsgBox Error$
    Resume Exit_Stampa_Click
End Sub

Private Sub StampaPremiazioni_Click()
On Error GoTo Err_StampaPremiazioni_Click
    Premiazioni = True
    Dim DocName As String
    Forms!ImpostaLocalitàMeeting!StampaIntestazione = Me.StIntestazione
    Forms!ImpostaLocalitàMeeting!SaltoPaginaSesso = Me.StSaltoPagSesso
    DocName = "ReportRisultati"
    DoCmd.OpenReport DocName, A_PREVIEW

Exit_StampaPremiazioni_Click:
    Exit Sub
Err_StampaPremiazioni_Click:
    DoCmd.Echo True
    DoCmd.SetWarnings True
    MsgBox Error$
    Resume Exit_StampaPremiazioni_Click
End Sub
Sub LeggiRecordManifestazione()
    On Error Resume Next
    Dim FineAnnoN As Integer
    Dim FineStagione As Integer

    RecManifestazione = Nz(DLookup("TempoRecord", "TempiRecord", "Gara = '" & Me.IdGara & "' And Sesso = '" & Me.Sesso & "'" & " And Cat = """ & Categoria & """"), 0)
    If RecManifestazione = 0 And Len(Trim$(Nz(Categoria, ""))) > 0 And Me!TipoAtleta = "M" Then RecManifestazione = 10000
    On Error GoTo 0
    If Len(Trim$(Nz(Categoria, ""))) > 0 And Me.TempoGara > 0 Then
        If TempoGara <= RecManifestazione Then
            Me!Primato = 4
            Me!PrimatoCat = Categoria
            If RecManifestazione <> 10000 Then
                Me!PrimatoPrec = RecManifestazione
            Else
                Me!PrimatoPrec = ""
            End If
            Me.DescPrimatoTxt.Visible = True
        End If
    Else
        Me!Primato = 0
        'Me!PrimatoCat = 0
        Me!PrimatoPrec = ""
        Me.DescPrimatoTxt.Visible = False
    End If
End Sub
Sub VisualizzaRecordManifestazione()
    If TempoGara <= RecManifestazione And Me!TipoAtleta = "M" Then
        Me!Primato = 4
        Me!PrimatoCat = Categoria
        Me!PrimatoPrec = RecManifestazione
        Me.DescPrimatoTxt.Visible = True
    Else
        Me.DescPrimatoTxt.Visible = False
        Me!Primato = 0
        'Me!PrimatoCat = 0
        Me!PrimatoPrec = 0
    End If
End Sub
