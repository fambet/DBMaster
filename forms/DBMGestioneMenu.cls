Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database
Option Explicit
' =============================================================================
' Maschera DBMGestioneMenu - editor del menu dell'applicativo
'
' Si apre dalla voce di menu "Gestione menu" (DBMMenuApriGestione), solo in
' modalita' manutenzione e con la gestione strutturale installata.
' Uso:
'   1) scegliere una voce (elenco "Percorsi barra" o elenco a sinistra);
'   2) Modifica / Nuovo comando / Nuovo menu, compilare e Salva
'      (oppure Sposta su/giu, Elimina, Annulla rimozione);
'   3) Verifica (piano nel log, nessuna modifica), poi Applica: solo ora la
'      barra del menu cambia davvero.
' Il lavoro vero e' nei moduli comuni modDBMMenuStruttura e
' modDBMGestioneMenu; qui c'e' solo la gestione del pannello.
'
' MASCHERA COMUNE: identica in DBMaster e DBMeeting. La barra proposta
' all'apertura e il titolo vengono da NOME_BARRA_MENU e NOME_APPLICATIVO
' (modulo delle costanti del programma).
'
' REGISTRO MODIFICHE
'   27/11/2026  Versione DBMeeting (editor v3).
'   19/12/2026  Portata in DBMaster: barra e titolo dalle costanti del
'               programma, errori anche nel registro (modErrori), commenti.
' =============================================================================

' Stato del pannello:
'   mID          voce selezionata (0 = nessuna)
'   mIDPrecedente voce selezionata prima di "Nuovo ..." (per Annulla)
'   mInModifica  True mentre il pannello e' in modifica
'   mNuova       True se si sta creando una voce nuova
'   mTipo        1 = comando, 10 = menu
'   mBarra       barra della voce
'   mFirma       impronta della riga all'apertura (vedi DBMMenuFirmaRiga)
'   mPadreVista / mBarraVista  menu mostrato nell'elenco a sinistra

Private mID As Long
Private mIDPrecedente As Long
Private mInModifica As Boolean
Private mNuova As Boolean
Private mTipo As Long
Private mBarra As String
Private mFirma As String
Private mPadreVista As Long
Private mBarraVista As String

' Apertura consentita solo in manutenzione e a struttura installata.
Private Sub Form_Open(Cancel As Integer)
    On Error GoTo errore
    If Not DBMMenuManutenzioneAttiva() Or Not DBMMenuSchemaStruttura() Then
        MsgBox "Gestione menu disponibile dopo l'installazione e solo in manutenzione.", vbInformation
        Cancel = True
    End If
    Exit Sub
errore:
    Cancel = True
    MsgBox Err.Description, vbExclamation
End Sub

Private Sub Form_Load()
    On Error GoTo errore
    Me.Caption = "Gestione menu " & NOME_APPLICATIVO
    Me!cboBarra.RowSource = "SELECT DISTINCT NomeBarra FROM TabMenuLegacyConfig ORDER BY NomeBarra"
    ' Barra principale del programma (modulo delle costanti del programma).
    Me!cboBarra = NOME_BARRA_MENU
    Me!chkMostraEliminate = False
    CaricaElenco
    SvuotaDettaglio
    ImpostaModifica False
    CaricaOrdine
    Exit Sub
errore:
    MostraErrore "Inizializzazione", Err.Number, Err.Description
End Sub

' Elenco "Percorsi barra": tutte le voci della barra scelta, in ordine di menu.
Private Sub CaricaElenco()
    Dim sql As String
    sql = "SELECT ID, '[' & StatoVoce & '] ' & NomeBarra & ' > ' & DBMMenuPercorsoVoce(ID) AS Voce FROM TabMenuLegacyConfig WHERE 1=1 "
    If Not CBool(Nz(Me!chkMostraEliminate, False)) Then sql = sql & "AND StatoVoce<>'ELIMINATA' "
    If Not IsNull(Me!cboBarra) Then sql = sql & "AND NomeBarra='" & Replace(CStr(Me!cboBarra), "'", "''") & "' "
    Me!cboVoce.RowSource = sql & "ORDER BY NomeBarra,DBMMenuChiaveVoce(ID),ID"
    Me!cboVoce.Requery
End Sub

' Menu che possono contenere la voce (esclusi la voce stessa e i riservati).
Private Sub CaricaPadri()
    Me!cboPadre.RowSource = "SELECT ID, DBMMenuPercorsoVoce(ID) AS Percorso FROM TabMenuLegacyConfig " & _
        "WHERE TipoControlloCodice=10 AND StatoVoce IN ('ATTIVA','NUOVA') AND ID<>" & mID & _
        " AND NomeBarra='" & Replace(mBarra, "'", "''") & _
        "' AND Nz(TagOriginale,'')<>'TastoShift' ORDER BY DBMMenuChiaveVoce(ID),ID"
    Me!cboPadre.Requery
End Sub

Private Sub cboBarra_AfterUpdate()
    On Error GoTo errore
    mID = 0
    Me!cboVoce = Null
    CaricaElenco
    SvuotaDettaglio
    CaricaOrdine
    Exit Sub
errore:
    MostraErrore "Filtro barra", Err.Number, Err.Description
End Sub

Private Sub chkMostraEliminate_AfterUpdate()
    On Error GoTo errore
    mID = 0
    Me!cboVoce = Null
    CaricaElenco
    SvuotaDettaglio
    CaricaOrdine
    Exit Sub
errore:
    MostraErrore "Filtro stato", Err.Number, Err.Description
End Sub

Private Sub cboVoce_AfterUpdate()
    On Error GoTo errore
    mID = CLng(Nz(Me!cboVoce, 0))
    CaricaDettaglio
    Exit Sub
errore:
    MostraErrore "Selezione", Err.Number, Err.Description
End Sub

Private Sub SvuotaDettaglio()
    Dim Nome As Variant
    For Each Nome In Split("txtOriginale|txtPercorso|txtTipo|txtTag|txtAzione|txtDescrizione|txtTooltip|cboPadre", "|")
        Me.Controls(CStr(Nome)) = Null
    Next Nome
    For Each Nome In Split("chkLocalita|chkManutenzione|chkNascondi|chkVisibile|chkAbilitata|chkGruppo", "|")
        Me.Controls(CStr(Nome)) = False
    Next Nome
    Me!lblEsito.Caption = "Selezionare una voce o una barra per l'inserimento."
    PulsantiVoce False, False
End Sub

Private Sub PulsantiVoce(ByVal modificabile As Boolean, ByVal inRimozione As Boolean)
    Me!cmdModifica.Enabled = modificabile
    Me!cmdSu.Enabled = modificabile
    Me!cmdGiu.Enabled = modificabile
    Me!cmdElimina.Enabled = modificabile
    Me!cmdAnnullaRimozione.Enabled = inRimozione
End Sub

' Riempie il pannello con la voce mID e controlla se e' risolvibile nella barra.
Private Sub CaricaDettaglio()
    Dim db As Object, rs As Object, ctl As Object, esito As String, stato As String, protetta As Boolean
    Dim Numero As Long, Descrizione As String
    On Error GoTo errore
    SvuotaDettaglio
    If mID = 0 Then
        CaricaOrdine
        Exit Sub
    End If
    Set db = CurrentDb
    Set rs = db.OpenRecordset("SELECT * FROM TabMenuLegacyConfig WHERE ID=" & mID, 4)
    If rs.EOF Then Err.Raise 5, , "Voce non trovata."
    mBarra = CStr(rs!nomeBarra)
    mTipo = CLng(rs!TipoControlloCodice)
    stato = CStr(rs!StatoVoce)
    protetta = DBMMenuVoceProtetta(rs)
    Me!txtOriginale = Nz(rs!Caption, "")
    Me!txtPercorso = mBarra & " > " & DBMMenuPercorsoVoce(mID)
    Me!txtTipo = IIf(mTipo = 10, "Menu / sottomenu", "Comando")
    Me!txtTag = Nz(rs!TagNuovo, Nz(rs!tagVoce, Nz(rs!TagOriginale, "")))
    Me!txtAzione = Nz(rs!onAction, "")
    Me!txtDescrizione = Nz(rs!captionNuova, rs!Caption)
    Me!txtTooltip = Nz(rs!TooltipText, "")
    Me!chkLocalita = CBool(Nz(rs!RichiedeManifestazione, False))
    Me!chkManutenzione = CBool(Nz(rs!SoloInManutenzione, False))
    Me!chkNascondi = CBool(Nz(rs!NascondiSeNonAbilitata, False))
    Me!chkVisibile = CBool(Nz(rs!VisibileBase, True))
    Me!chkAbilitata = CBool(Nz(rs!AbilitatoBase, True))
    Me!chkGruppo = CBool(Nz(rs!BeginGroup, False))
    CaricaPadri
    Me!cboPadre = rs!IdPadre
    mFirma = DBMMenuFirmaRiga(rs)
    esito = stato
    If stato = "ATTIVA" Or (stato = "DA_ELIMINARE" And Len(CStr(Nz(rs!PercorsoIndici, ""))) > 0) Then
        Set ctl = DBMMenuRisolvi(rs, esito)
    End If
    Me!lblEsito.Caption = "ID " & mID & " - " & stato & " - " & esito & IIf(protetta, " - RISERVATA", "")
    PulsantiVoce (Not protetta And (mTipo = 1 Or mTipo = 10) And (stato = "ATTIVA" Or stato = "NUOVA")), _
        (Not protetta And stato = "DA_ELIMINARE")
    rs.Close
    CaricaOrdine
    Exit Sub
errore:
    Numero = Err.Number
    Descrizione = Err.Description
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close
    On Error GoTo 0
    Err.Raise Numero, "CaricaDettaglio", Descrizione
End Sub

' Passa il pannello in modifica (attiva = True) o in consultazione.
Private Sub ImpostaModifica(ByVal attiva As Boolean)
    Dim Nome As Variant
    If attiva Then
        Me!txtDescrizione.SetFocus
    Else
        Me!cboVoce.Enabled = True
        Me!cboVoce.SetFocus
    End If
    For Each Nome In Split("txtDescrizione|txtTooltip|chkLocalita|chkManutenzione|chkNascondi|chkVisibile|chkAbilitata|chkGruppo|cboPadre", "|")
        Me.Controls(CStr(Nome)).Locked = Not attiva
    Next Nome
    Me!txtAzione.Locked = Not (attiva And mTipo = 1)
    Me!cboBarra.Enabled = Not attiva
    Me!cboVoce.Enabled = Not attiva
    Me!chkMostraEliminate.Enabled = Not attiva
    Me!cmdSalva.Enabled = attiva
    Me!cmdAnnulla.Enabled = attiva
    Me!cmdVerifica.Enabled = Not attiva
    Me!cmdApplica.Enabled = Not attiva
    Me!cmdNuovoComando.Enabled = Not attiva
    Me!cmdNuovoMenu.Enabled = Not attiva
    Me!lstOrdine.Enabled = Not attiva
    Me!cmdApriMenu.Enabled = Not attiva
    Me!cmdLivelloSu.Enabled = Not attiva
    If attiva Then PulsantiVoce False, False
    mInModifica = attiva
End Sub

Private Sub cmdModifica_Click()
    On Error GoTo errore
    If mID = 0 Or mInModifica Then Exit Sub
    If Not DBMMenuManutenzioneAttiva() Then Err.Raise 5, , "Manutenzione non attiva."
    mNuova = False
    ImpostaModifica True
    Exit Sub
errore:
    MostraErrore "Modifica", Err.Number, Err.Description
End Sub

' Prepara il pannello per una voce nuova (1 = comando, 10 = menu): il padre
' proposto e' il menu selezionato o il padre della voce selezionata.
Private Sub PreparaNuova(ByVal Tipo As Long)
    Dim db As Object, rs As Object, padre As Variant
    If mInModifica Then Exit Sub
    mIDPrecedente = mID
    padre = Null
    If mID > 0 Then
        Set db = CurrentDb
        Set rs = db.OpenRecordset("SELECT * FROM TabMenuLegacyConfig WHERE ID=" & mID, 4)
        mBarra = CStr(rs!nomeBarra)
        If CLng(rs!TipoControlloCodice) = 10 And (CStr(rs!StatoVoce) = "ATTIVA" Or CStr(rs!StatoVoce) = "NUOVA") And Not DBMMenuVoceProtetta(rs) Then
            padre = mID
        Else
            padre = rs!IdPadre
        End If
        rs.Close
    Else
        If IsNull(Me!cboBarra) Then Err.Raise 5, , "Selezionare prima una barra oppure una voce di riferimento."
        mBarra = CStr(Me!cboBarra)
    End If
    mID = 0
    mTipo = Tipo
    mNuova = True
    SvuotaDettaglio
    Me!txtTipo = IIf(Tipo = 10, "Nuovo menu", "Nuovo comando")
    Me!txtOriginale = "(nuova voce)"
    Me!txtPercorso = mBarra
    Me!chkVisibile = True
    Me!chkAbilitata = True
    Me!chkManutenzione = True
    Me!chkNascondi = True
    CaricaPadri
    Me!cboPadre = padre
    Me!lblEsito.Caption = "Nuova voce: salvare, verificare e applicare."
    ImpostaModifica True
End Sub

Private Sub cmdNuovoComando_Click()
    On Error GoTo errore
    PreparaNuova 1
    Exit Sub
errore:
    MostraErrore "Nuovo comando", Err.Number, Err.Description
End Sub

Private Sub cmdNuovoMenu_Click()
    On Error GoTo errore
    PreparaNuova 10
    Exit Sub
errore:
    MostraErrore "Nuovo menu", Err.Number, Err.Description
End Sub

Private Sub cmdSalva_Click()
    On Error GoTo errore
    If Not mInModifica Then Exit Sub
    mID = DBMMenuSalvaPannello(Me, mID, mNuova, mBarra, mTipo, mFirma)
    mNuova = False
    ImpostaModifica False
    CaricaElenco
    Me!cboVoce = mID
    CaricaDettaglio
    MsgBox "Configurazione salvata. Eseguire Verifica, quindi Applica.", vbInformation
    Exit Sub
errore:
    MostraErrore "Salvataggio", Err.Number, Err.Description
End Sub

Private Sub cmdAnnulla_Click()
    On Error GoTo errore
    If mNuova Then mID = mIDPrecedente
    mNuova = False
    ImpostaModifica False
    Me!cboVoce = IIf(mID > 0, mID, Null)
    CaricaDettaglio
    If mID = 0 Then CaricaOrdine
    Exit Sub
errore:
    MostraErrore "Annullamento", Err.Number, Err.Description
End Sub

Private Sub Sposta(ByVal direzione As Long)
    If mID = 0 Or mInModifica Then Exit Sub
    If Not DBMMenuSpostaVoce(mID, direzione) Then
        MsgBox "La voce e gia all'estremita del menu.", vbInformation
        Exit Sub
    End If
    CaricaElenco
    Me!cboVoce = mID
    CaricaDettaglio
End Sub

Private Sub cmdSu_Click()
    On Error GoTo errore
    Sposta -1
    Exit Sub
errore:
    MostraErrore "Spostamento", Err.Number, Err.Description
End Sub

Private Sub cmdGiu_Click()
    On Error GoTo errore
    Sposta 1
    Exit Sub
errore:
    MostraErrore "Spostamento", Err.Number, Err.Description
End Sub

Private Sub cmdElimina_Click()
    On Error GoTo errore
    If mID = 0 Or mInModifica Then Exit Sub
    Call DBMMenuSegnaRimozione(mID)
    CaricaElenco
    Me!cboVoce = mID
    CaricaDettaglio
    Exit Sub
errore:
    MostraErrore "Rimozione", Err.Number, Err.Description
End Sub

Private Sub cmdAnnullaRimozione_Click()
    On Error GoTo errore
    If mID = 0 Or mInModifica Then Exit Sub
    Call DBMMenuAnnullaRimozione(mID)
    CaricaElenco
    Me!cboVoce = mID
    CaricaDettaglio
    Exit Sub
errore:
    MostraErrore "Annullamento rimozione", Err.Number, Err.Description
End Sub

Private Sub cmdVerifica_Click()
    On Error GoTo errore
    Call DBMMenuEditorVerifica
    Exit Sub
errore:
    MostraErrore "Verifica", Err.Number, Err.Description
End Sub

Private Sub cmdApplica_Click()
    On Error GoTo errore
    If mInModifica Then Exit Sub
    Call DBMMenuApplicaConfigurazione(True)
    CaricaElenco
    If mID > 0 Then CaricaDettaglio
    MsgBox "Operazioni applicate al menu. Consultare il log nella cartella del frontend.", vbInformation
    Exit Sub
errore:
    MostraErrore "Applicazione", Err.Number, Err.Description
End Sub

Private Sub cmdChiudi_Click()
    DoCmd.Close acForm, Me.Name, acSaveNo
End Sub

Private Sub Form_Unload(Cancel As Integer)
    If Not mInModifica Then Exit Sub
    Cancel = (MsgBox("Chiudere perdendo la modifica non salvata?", _
        vbQuestion Or vbYesNo Or vbDefaultButton2, "Gestione menu") <> vbYes)
End Sub

' Messaggio d'errore comune del pannello, scritto anche nel registro.
Private Sub MostraErrore(ByVal fase As String, ByVal Numero As Long, ByVal Descrizione As String)
    RegistraEvento "DBMGestioneMenu." & fase, "Errore " & Numero & ": " & Descrizione
    MsgBox fase & " interrotta: " & Numero & vbCrLf & Descrizione, vbExclamation
End Sub



' Elenco a sinistra: le voci sorelle della voce selezionata, nell'ordine
' proposto (quello che la barra avra' dopo Applica).
Private Sub CaricaOrdine()
    Dim db As Object, rs As Object, padre As Long, barra As String
    If mID > 0 Then
        Set db = CurrentDb
        Set rs = db.OpenRecordset("SELECT NomeBarra,IDPadre FROM TabMenuLegacyConfig WHERE ID=" & mID, 4)
        If rs.EOF Then Exit Sub
        barra = CStr(rs!nomeBarra)
        padre = CLng(Nz(rs!IdPadre, 0))
        rs.Close
    Else
        barra = CStr(Nz(Me!cboBarra, NOME_BARRA_MENU))
        padre = 0
    End If
    MostraOrdine padre, barra
End Sub

Private Sub MostraOrdine(ByVal padre As Long, ByVal barra As String)
    Dim sql As String, db As Object, rs As Object, ctl As Object, esito As String
    Dim Titolo As String, posizione As String, selezionataInVista As Boolean
    mPadreVista = padre
    mBarraVista = barra
    Titolo = barra
    If padre > 0 Then Titolo = Titolo & " > " & DBMMenuPercorsoVoce(padre)
    Me!lblMenuVista.Caption = Titolo
    sql = "SELECT ID, OrdineVisualizzazione AS Pos, " & _
        "Replace(Nz(CaptionNuova,Caption),'&','') AS Voce, StatoVoce AS Stato FROM TabMenuLegacyConfig " & _
        "WHERE NomeBarra='" & Replace(barra, "'", "''") & "' AND " & _
        IIf(padre = 0, "IDPadre Is Null", "IDPadre=" & padre)
    If Not CBool(Nz(Me!chkMostraEliminate, False)) Then sql = sql & " AND StatoVoce<>'ELIMINATA'"
    Me!lstOrdine.RowSource = sql & " ORDER BY OrdineVisualizzazione,ID"
    Me!lstOrdine.Requery
    Me!lstOrdine = Null
    If mID > 0 Then
        Set db = CurrentDb
        Set rs = db.OpenRecordset(sql & " AND ID=" & mID, 4)
        selezionataInVista = Not rs.EOF
        If selezionataInVista Then Me!lstOrdine = mID
        rs.Close
    End If
    Me!cmdSu.Enabled = Me!cmdSu.Enabled And selezionataInVista
    Me!cmdGiu.Enabled = Me!cmdGiu.Enabled And selezionataInVista
    Me!lblPosizione.Caption = "Selezionare una riga; Su/Giu prepara il nuovo ordine. Applica aggiorna la barra."
    If mID > 0 And selezionataInVista Then
        Set db = CurrentDb
        Set rs = db.OpenRecordset("SELECT * FROM TabMenuLegacyConfig WHERE ID=" & mID, 4)
        If Not rs.EOF Then
            posizione = "Proposta: " & rs!OrdineVisualizzazione
            If CStr(rs!StatoVoce) = "NUOVA" Then
                posizione = posizione & " | Barra: da creare"
            ElseIf CStr(rs!StatoVoce) = "ELIMINATA" Then
                posizione = posizione & " | Barra: eliminata"
            Else
                Set ctl = DBMMenuRisolvi(rs, esito)
                If ctl Is Nothing Then
                    posizione = posizione & " | Barra: non risolta"
                Else
                    posizione = posizione & " | Indice attuale: " & ctl.index
                End If
            End If
            Me!lblPosizione.Caption = posizione
        End If
        rs.Close
    End If
End Sub

Private Sub lstOrdine_AfterUpdate()
    On Error GoTo errore
    If mInModifica Or IsNull(Me!lstOrdine) Then Exit Sub
    mID = CLng(Me!lstOrdine)
    Me!cboVoce = mID
    CaricaDettaglio
    Exit Sub
errore:
    MostraErrore "Selezione nell'elenco", Err.Number, Err.Description
End Sub

Private Sub cmdApriMenu_Click()
    On Error GoTo errore
    If mInModifica Then Exit Sub
    If mID = 0 Or mTipo <> 10 Then
        MsgBox "Selezionare un menu per mostrarne le voci interne.", vbInformation
        Exit Sub
    End If
    MostraOrdine mID, mBarra
    Exit Sub
errore:
    MostraErrore "Apertura menu", Err.Number, Err.Description
End Sub

Private Sub cmdLivelloSu_Click()
    Dim idMenu As Long
    On Error GoTo errore
    If mInModifica Then Exit Sub
    idMenu = mPadreVista
    If idMenu = 0 Then Exit Sub
    mID = idMenu
    Me!cboVoce = mID
    CaricaDettaglio
    Exit Sub
errore:
    MostraErrore "Livello precedente", Err.Number, Err.Description
End Sub
