Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Option Compare Database   'Utilizza il tipo di ordinamento del database per i confronti fra stringhe
Dim FiltroAtleta As Boolean
Dim mFiltroMancanti As Boolean
Dim mFiltroBatteria As Boolean
' revisione 01/01/2027: maschera da riaprire alla chiusura quando la scheda e'
' stata aperta da RisultatiPerBatteria (vedi MostraAtleta). Vuota = OpenArgs.
Private mTornaA As String
' revisione 17/12/2026 (rettifiche): tempo gara prima del salvataggio, letto in
' Form_BeforeUpdate e usato in Form_AfterUpdate per riconoscere una rettifica.
Private mTempoPrecedente As Double
' Colori delle caselle del tempo: normale e tempo rettificato dai giudici.
Private Const COLORE_TEMPO_NORMALE As Long = 16776960      ' azzurro, come nella maschera
Private Const COLORE_TEMPO_RETTIFICATO As Long = 33023     ' arancione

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
' rev. 01/01/2027: le regole (punti, primati, ora, esito) sono in
' modRisultatiGara, in comune con la maschera RisultatiPerBatteria. Qui restano
' le domande all'operatore e il passaggio dei valori da e verso i campi.
Private Sub CentGTxt_Exit(Cancel As Integer)
    Dim r As RisultatoGara
    On Error GoTo err_CentGTxt_Exit
    LeggiCampi r
    If r.CodGara Like "aus*" Then
        r.secondi = Nz(Me!TempoGara, 0)           ' Australiana: il tempo non si scrive qui
    Else
        ' le ore ora contano: prima una gara oltre l'ora perdeva 60 minuti
        ImpostaTempo r, r.TOre, r.TMin, r.TSec, r.TCent
    End If
    If r.secondi = 0 And Nz(Me!TempoGara.OldValue, 0) > 0 Then
        If MsgBox("ATTENZIONE!!!" & vbCrLf & vbCrLf & "Confermi la cancellazione del tempo gara??", _
                  vbExclamation + vbYesNo + vbDefaultButton2, "Cancellazione tempo gara") = vbNo Then
            Me.Undo                               ' tutto il risultato torna com'era in archivio
            Me!CentGTxt = Format(Nz(Me!CentG, 0), "00")
            Me.CercaRegistrazione.SetFocus
            Exit Sub
        End If
    End If
    If TempoDaVerificare(r) Then
        Beep
        MsgBox "Attenzione!!!." & vbCr & vbLf & "Verificare tempo inserito.", vbExclamation, "Verifica tempo Gara"
    End If
    CalcolaRisultato r
    ScriviCampi r
    DoCmd.RunCommand acCmdSaveRecord
    If r.Esito = RG_ASSENTE Then
        ' DOPO il salvataggio: la query guarda l'esito scritto in archivio (prima
        ' partiva prima e i passaggi dell'assente restavano).
        DoCmd.SetWarnings False
        EseguiQuery "cmdCancPassaggiAssenti"
    End If
exit_CentGTxt_Exit:
    DoCmd.SetWarnings True
    Exit Sub
err_CentGTxt_Exit:
    GestisciErrore "RisultatiConRegistrazione.CentGTxt_Exit"
    Resume exit_CentGTxt_Exit
End Sub

' rev. 01/01/2027: campi della scheda -> variabile usata da modRisultatiGara.
Private Sub LeggiCampi(ByRef r As RisultatoGara)
    r.idGaraLoc = Nz(Me!IdGaraLocalità, 0)
    r.codAtleta = Nz(Me!CodiceAtleta, "")
    r.CodGara = Nz(Me!IdGara, "")
    r.SessoAtleta = Nz(Me!Sesso, "")
    r.CodVasca = Nz(Me!IdVasca, 0)
    r.Categoria = Nz(Me!Categoria, "")
    r.CategoriaPrimato = Nz(Me!PrimatoCat, "")
    r.TipoAtleta = Nz(Me!TipoAtleta, "")
    r.Nazione = Nz(Me!Nazione, "")
    r.Europea = Nz(Me!Europea, False)
    r.TipoCrono = Nz(Me!TipoCrono, "")
    r.TipoPunti = Nz(Me!TipoPunteggio, 0)
    r.GaraConPunti = Nz(Me!FlagPunteggio, False)
    r.AtletaConPunti = Nz(Me!FlagPunti, False)
    r.InClassifica = Nz(Me!GaraValida, False)
    r.PiazzamentoManuale = Nz(Me!PiazzManuale, False)
    r.SecondiIscrizione = Nz(Me!TempoIscrizione, 0)
    r.TOre = Nz(Me!OreG, 0)
    r.TMin = Nz(Me!MinG, 0)
    r.TSec = Nz(Me!SecG, 0)
    r.TCent = Nz(Me!CentG, 0)
    r.secondi = Nz(Me!TempoGara, 0)
    r.Esito = Nz(Me!EsitoGara, RG_ASSENTE)
    r.CodSqualifica = Nz(Me!Squalifica, 0)
    r.OraDellaGara = Nz(Me!OraGara, "")
    r.PuntiGara = Nz(Me!Punteggio, 0)
    r.PuntiGara2 = Nz(Me!Punteggio2, 0)
    r.PuntiTabella = Nz(Me!PuntiTab, 0)
    r.Posizione = Nz(Me!Piazzamento, 0)
    r.PosizioneRegione = Nz(Me!PiazzamentoRegione, 0)
    r.PosizioneVeterani = Nz(Me!PiazzamentoVeterani, 0)
    r.PosizioneAssoluta = Nz(Me!PiazzAss, 0)
    r.CodPrimato = Nz(Me!Primato, 0)
    r.TempoPrimatoPrec = Nz(Me!PrimatoPrec, 0)
End Sub

' rev. 01/01/2027: variabile -> campi della scheda. Si scrivono solo i valori
' davvero cambiati, per non "sporcare" il record passando da un campo all'altro.
Private Sub ScriviCampi(ByRef r As RisultatoGara)
    If Nz(Me!OreG, 0) <> r.TOre Then Me!OreG = r.TOre
    If Nz(Me!MinG, 0) <> r.TMin Then Me!MinG = r.TMin
    If Nz(Me!SecG, 0) <> r.TSec Then Me!SecG = r.TSec
    If Nz(Me!CentG, 0) <> r.TCent Then
        Me!CentG = r.TCent
        Me!CentGTxt = Format(r.TCent, "00")
    End If
    ' TempoGara in archivio ha meno cifre: si confronta entro mezzo centesimo
    If Abs(Nz(Me!TempoGara, 0) - r.secondi) >= 0.005 Then Me!TempoGara = r.secondi
    If Nz(Me!EsitoGara, 0) <> r.Esito Then Me!EsitoGara = r.Esito
    If Nz(Me!Squalifica, 0) <> r.CodSqualifica Then Me!Squalifica = r.CodSqualifica
    If Nz(Me!OraGara, "") <> r.OraDellaGara Then Me!OraGara = r.OraDellaGara
    If Abs(Nz(Me!Punteggio, 0) - r.PuntiGara) >= 0.005 Then Me!Punteggio = r.PuntiGara
    If Abs(Nz(Me!Punteggio2, 0) - r.PuntiGara2) >= 0.005 Then Me!Punteggio2 = r.PuntiGara2
    If Abs(Nz(Me!PuntiTab, 0) - r.PuntiTabella) >= 0.005 Then Me!PuntiTab = r.PuntiTabella
    If Nz(Me!Piazzamento, 0) <> r.Posizione Then Me!Piazzamento = r.Posizione
    If Nz(Me!PiazzamentoRegione, 0) <> r.PosizioneRegione Then Me!PiazzamentoRegione = r.PosizioneRegione
    If Nz(Me!PiazzamentoVeterani, 0) <> r.PosizioneVeterani Then Me!PiazzamentoVeterani = r.PosizioneVeterani
    If Nz(Me!PiazzAss, 0) <> r.PosizioneAssoluta Then Me!PiazzAss = r.PosizioneAssoluta
    ScriviPrimato r
End Sub

' Primato: 0 se non c'e', mai vuoto (la stampa dei risultati perderebbe l'atleta).
Private Sub ScriviPrimato(ByRef r As RisultatoGara)
    If Nz(Me!Primato, -1) <> r.CodPrimato Then Me!Primato = r.CodPrimato
    If Abs(Nz(Me!PrimatoPrec, 0) - r.TempoPrimatoPrec) >= 0.005 Then Me!PrimatoPrec = r.TempoPrimatoPrec
    If r.CodPrimato = RG_PRIMATO_MANIFESTAZIONE And Nz(Me!PrimatoCat, "") <> r.CategoriaPrimato Then Me!PrimatoCat = r.CategoriaPrimato
    Me.DescPrimatoTxt.Visible = (r.CodPrimato > 0)
End Sub

' rev. 01/01/2027: cambiando atleta aggiorna il primato, utile per i tempi arrivati
' dal cronometro. Dopo la stampa della gara non si tocca piu': i primati
' definitivi li calcola la stampa. Prima questo controllo riscriveva il record a
' ogni passaggio e la gara stampata tornava da ristampare.
Private Sub AggiornaPrimato()
    Dim r As RisultatoGara
    On Error GoTo errore
    If Me.NewRecord Then Exit Sub
    LeggiCampi r
    Me.DescPrimatoTxt.Visible = (r.CodPrimato > 0)
    If r.secondi = 0 And r.CodPrimato = 0 Then Exit Sub        ' ancora da inserire
    If Nz(DLookup("Stampato", "GareLocalità", "IdGaraLocalità = " & r.idGaraLoc), False) Then Exit Sub
    CalcolaPrimato r
    ScriviPrimato r
    Exit Sub
errore:
    GestisciErrore "RisultatiConRegistrazione.AggiornaPrimato"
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
' rev. 01/01/2027: la scelta dell'esito usa le regole comuni (ImpostaEsito).
Private Sub EsitoGara_AfterUpdate()
    Dim r As RisultatoGara
    LeggiCampi r
    ImpostaEsito r, Me!EsitoGara              ' l'assente perde il tempo
    ScriviCampi r
    ' punti, salvataggio e passaggi degli assenti; se c'era un tempo chiede conferma
    Call CentGTxt_Exit(0)
    If Nz(Me!EsitoGara, 0) = RG_SQUALIFICATO Then Me.Squalifica.SetFocus
    MostraNotaSqualifica
End Sub

' rev. 02/01/2027: scegliendo direttamente il tipo l'atleta diventa squalificato
' (prima serviva anche il pulsante Squalif.). "Ritirato" toglie il tempo: se
' c'era, CentGTxt_Exit chiede conferma e con No rimette tutto com'era.
Private Sub Squalifica_AfterUpdate()
    Dim r As RisultatoGara
    If Nz(Me!Squalifica, 0) = 0 Then Exit Sub
    LeggiCampi r
    ImpostaEsito r, RG_SQUALIFICATO, Me!Squalifica
    ScriviCampi r
    Call CentGTxt_Exit(0)
    MostraNotaSqualifica
End Sub

Private Sub FiltroMancanti_Click()
On Error GoTo Err_FiltroMancanti_Click

    Dim FiltroTemp As String
    ' rev. 27/12/2026 (come DBMeeting): tolte le caselle Inseriti/Rimanenti; il
    ' numero di atleti ancora da inserire si calcola qui, solo quando serve
    ' (prima si ricalcolava a ogni cambio di record).
    If AtletiDaInserire() <> 0 Then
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

' Atleti presenti senza risultato nella gara aperta (stesse query delle
' vecchie caselle Inseriti/Rimanenti).
Private Function AtletiDaInserire() As Long
    AtletiDaInserire = Nz(DLookup("Presenti", "QryRisultatiPresenti"), 0) - Nz(DLookup("RisultatiInseriti", "QryRisultatiInseriti"), 0)
End Function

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
    ' 02/01/2027: squalifica tolta o di altro tipo, la sua precisazione non vale piu'
    If SqualificaCambiata() Then
        If Not IsNull(Me!NotaSqualifica) Then Me!NotaSqualifica = Null
    End If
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
    MostraNotaSqualifica
    DoCmd.SetWarnings False
    Set db = CurrentDb()
    Set QdfResetRistampa = db.QueryDefs("QCmdResetRistampa")
    QdfResetRistampa.Parameters("GaraImp") = Me!IdGaraLocalità
    QdfResetRistampa.Execute
    QdfResetRistampa.Close
    DoCmd.SetWarnings True
End Sub
Private Sub Form_Close()
    DoCmd.SetWarnings False
    On Error Resume Next
    If Len(mTornaA) > 0 Then
        Call ChiudiMaschera(mTornaA, Me.Name)     ' rev. 01/01/2027: torna alla batteria
    ElseIf Not IsNull(Me.OpenArgs) Then
        DoCmd.OpenForm (Me.OpenArgs), , , , , , Me.Name
    Else
        DoCmd.OpenForm "Inizio"
    End If
    DoCmd.SetWarnings True
End Sub
Private Sub Form_Current()
    AggiornaPrimato                       ' rev. 01/01/2027: regole in modRisultatiGara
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
        Me.OreG.Enabled = False
        Me.MinG.Enabled = False
        Me.SecG.Enabled = False
        Me.CentGTxt.Enabled = False
    Else
        'LabelAustraliana.Visible = False
        'GaraAustraliana.Visible = False
        'LabelTIscrizione.Visible = True
        'Me.TempoIscrizioneTxt.Visible = True
        Me.OreG.Enabled = True
        Me.MinG.Enabled = True
        Me.SecG.Enabled = True
        Me.CentGTxt.Enabled = True
        Me.PiazzManuale.TabStop = False
        Me.Piazzamento.TabStop = False
    End If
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
    MostraNotaSqualifica
End Sub

' revisione 17/12/2026 (rettifiche): caselle del tempo arancioni se il tempo
' e' stato rettificato; passando il mouse si vede il tempo del cronometro.
Private Sub MostraStatoRettifica()
    Dim Testo As String, colore As Long
    On Error Resume Next
    If Me.NewRecord Then Exit Sub
    Testo = DescrizioneRettifica(Nz(Me!IdGaraLocalità, 0), Nz(Me!CodiceAtleta, ""))
    colore = IIf(Len(Testo) > 0, COLORE_TEMPO_RETTIFICATO, COLORE_TEMPO_NORMALE)
    Me.MinG.BackColor = colore: Me.MinG.ControlTipText = Testo
    Me.SecG.BackColor = colore: Me.SecG.ControlTipText = Testo
    Me.CentGTxt.BackColor = colore: Me.CentGTxt.ControlTipText = Testo
End Sub
Private Sub Form_Open(Cancel As Integer)
    SelezioneGara = DLookup("IdGaraLocalità", "QGareLocalitàNoStaffette")
    SelezioneGara_AfterUpdate
    PreparaBarraStampa Me        ' casella Risultati web (modAzioniRisultati)
End Sub

' rev. 01/01/2027: 65 minuti diventano 1 ora e 5 minuti (casella ore sotto il
' tempo); le stampe oltre l'ora scrivono ore e minuti separati.
Private Sub MinG_AfterUpdate()
    If IsNull(MinG) Then
        MinG = 0
    End If
    If MinG > 59 Then
        OreG = MinG \ 60
        MinG = MinG Mod 60
    End If
End Sub

' La casella delle ore viene dopo i centesimi: qui si rifa' tutto il calcolo.
Private Sub OreG_AfterUpdate()
    If IsNull(OreG) Then
        OreG = 0
    End If
    Call CentGTxt_Exit(0)
End Sub

Private Sub Passaggi_Click()
On Error GoTo Err_Passaggi_Click

    ' rev. 01/01/2027: atleta e maschera di ritorno passano da modPassaggi
    ApriPassaggi Nz(Me!IdGaraLocalità, 0), Nz(Me!CodiceAtleta, ""), Me!Registrazione, _
                 Nz(Me!Atleta, ""), Nz(Me!Descgara, ""), Me.Name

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
' ---- Barra dei pulsanti nel piede (rev. 27/12/2026, come DBMeeting) ----
' Tutto il lavoro e' in modAzioniRisultati, uguale per le due maschere dei
' risultati: qui si passa solo la maschera.
Private Sub Stampa_Click()
    AzioneStampaIndividuale Me
End Sub

Private Sub StampaPremiazioni_Click()
    AzionePremiazioniIndividuale Me
End Sub

Private Sub BatterieOnline_Click()
    AzioneBatterieOnline Me
End Sub

' =============================================================================
'  COLLEGAMENTO CON LA MASCHERA PER BATTERIA (01/01/2027)
' =============================================================================

' =============================================================================
'  PRECISAZIONE DELLA SQUALIFICA (02/01/2027, vedi modNotaSqualifica)
' =============================================================================

' True se esito o tipo di squalifica sono diversi da quelli in archivio. In caso
' di errore risponde False, cosi' la nota non si perde.
Private Function SqualificaCambiata() As Boolean
    On Error GoTo uscita
    SqualificaCambiata = Nz(Me!EsitoGara.Value, 0) <> Nz(Me!EsitoGara.OldValue, 0) Or _
                         Nz(Me!Squalifica.Value, 0) <> Nz(Me!Squalifica.OldValue, 0)
uscita:
End Function

' Pulsante "Nota squal.": acceso solo per gli squalificati, rosso e in grassetto
' se una nota c'e' (il testo si legge passando il mouse).
Private Sub MostraNotaSqualifica()
    Dim Nota As String
    On Error Resume Next
    If Not SqualificaCambiata() Then Nota = Nz(Me!NotaSqualifica, "")
    Me!NotaSq.Enabled = (Nz(Me!EsitoGara, 0) = RG_SQUALIFICATO)
    Me!NotaSq.ForeColor = IIf(Len(Nota) > 0, vbRed, vbBlack)
    Me!NotaSq.FontBold = (Len(Nota) > 0)
    Me!NotaSq.ControlTipText = IIf(Len(Nota) > 0, Nota, "Precisazione della squalifica per stampe e risultati online")
End Sub

Private Sub NotaSq_Click()
    Dim Testo As String
    On Error GoTo errore
    If Me.Dirty Then DoCmd.RunCommand acCmdSaveRecord     ' prima la squalifica, poi la sua nota
    Testo = Nz(Me!NotaSqualifica, "")
    If ChiediNotaSqualifica(Nz(Me!Atleta, ""), Nz(Me!Descgara, ""), Nz(Me!Squalifica, 0), Nz(Me!IdGara, ""), Testo) Then
        If Len(Testo) > 0 Then Me!NotaSqualifica = Testo Else Me!NotaSqualifica = Null
        DoCmd.RunCommand acCmdSaveRecord                  ' Form_AfterUpdate segna la gara da ristampare
    End If
    MostraNotaSqualifica
    Exit Sub
errore:
    GestisciErrore "RisultatiConRegistrazione.NotaSq_Click"
End Sub

' Chiamata da RisultatiPerBatteria: mostra un solo atleta (stesso filtro di
' "Cerca Atleta", limitato alla gara) e ricorda dove tornare alla chiusura.
' False se l'atleta non c'e' nella query della scheda.
Public Function MostraAtleta(ByVal idGaraLoc As Long, ByVal codAtleta As String, ByVal tornaA As String) As Boolean
    mTornaA = tornaA
    mFiltroMancanti = False
    mFiltroBatteria = False
    FiltroAtleta = True
    Me.Filter = "IdGaraLocalità = " & idGaraLoc & " And CodiceAtleta = '" & Replace(codAtleta, "'", "''") & "'"
    Me.FilterOn = True
    SelezioneGara = 0
    CercaRegistrazione.Requery
    MostraAtleta = (Me.RecordsetClone.RecordCount > 0)
End Function
