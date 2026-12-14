Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

' Stato della modifica in corso
Private mInModifica As Boolean
Private mIDInModifica As Long
Private mRipristinoRecord As Boolean
Private mNuovaVoce As Boolean

Private Sub cboNuovoMenuPadre_AfterUpdate()
    AggiornaOrdineNuovaVoce
End Sub
Private Sub cmdApplicaConfigurazione_Click()

    On Error GoTo GestioneErrore

    If mInModifica Then
        MsgBox "Concludere prima la modifica della voce.", _
               vbExclamation
        Exit Sub
    End If

    Dim idCorrente As Long
    Dim rsPosizione As Object

    idCorrente = CLng(Nz(Me!txtIDMenu.Value, 0))

    ' Applica le modifiche pendenti.
    Call ApplicaConfigurazioneMenuLegacy

    ' Aggiorna l'elenco, incluso DaGestire.
    Me.Requery

    ' Ripristina il record selezionato.
    If idCorrente > 0 Then

        Set rsPosizione = Me.RecordsetClone

        rsPosizione.FindFirst "ID=" & idCorrente

        If Not rsPosizione.NoMatch Then
            Me.Bookmark = rsPosizione.Bookmark
        End If

        rsPosizione.Close
        Set rsPosizione = Nothing

    End If

    Call AggiornaDettaglioVoceMenu
    Me.Repaint

    Exit Sub

GestioneErrore:

    Dim numeroErrore As Long
    Dim descrizioneErrore As String

    numeroErrore = Err.Number
    descrizioneErrore = Err.Description

    On Error Resume Next
    If Not rsPosizione Is Nothing Then rsPosizione.Close

    MsgBox "Errore aggiornamento maschera:" & _
           vbCrLf & numeroErrore & " - " & _
           descrizioneErrore, vbExclamation

End Sub

Private Sub cmdVerificaConfigurazione_Click()
    Call VerificaConfigurazioneMenuLegacy
End Sub

' ========================================================
' MASCHERA: GestioneMenuApplicativo
'
' Navigazione gerarchica per menu principale.
'
' Non modifica TabMenuLegacyConfig.
' Non modifica la CommandBar.
' ========================================================


Private Sub Form_Load()

    On Error GoTo GestioneErrore

    Me.cboMenuPrincipale.RowSourceType = "Table/Query"

    Me.cboMenuPrincipale.RowSource = _
        "SELECT ID, Replace([Caption],'&','') " & _
        "AS NomeMenu " & _
        "FROM TabMenuLegacyConfig " & _
        "WHERE IDPadre Is Null " & _
        "AND TipoControlloCodice=10 " & _
        "AND TagNuovo Is Not Null " & _
        "AND (StatoVoce Is Null " & _
        "OR StatoVoce<>'DISMESSA') " & _
        "ORDER BY OrdineVisualizzazione, ID;"

    Me.cboMenuPrincipale.Requery
    Me.cboMenuPrincipale = Null
    Me.FilterOn = False

    ' Inizializza la modalita' consultazione.
    mInModifica = False
    mIDInModifica = 0
    mRipristinoRecord = False

    ImpostaModalitaModifica False
    mNuovaVoce = False
    ImpostaControlliNuovaVoce False
    Me!cmdNuovaVoce.Enabled = True
    Exit Sub
GestioneErrore:

    MsgBox "Errore inizializzazione maschera:" & _
           vbCrLf & Err.Number & " - " & _
           Err.Description, vbExclamation

End Sub


' ========================================================
' SELEZIONE DI UN MENU PRINCIPALE
' ========================================================

Private Sub cboMenuPrincipale_AfterUpdate()

    On Error GoTo GestioneErrore

    Dim idMenu As Long
    Dim chiave As String
    Dim filtro As String

    If IsNull(Me.cboMenuPrincipale.Value) Then
        Me.FilterOn = False
        Exit Sub
    End If

    idMenu = CLng(Me.cboMenuPrincipale.Value)

    ' La chiave gerarchica identifica in modo univoco
    ' il menu selezionato e tutti i suoi discendenti.

    chiave = ChiaveOrdineGerarchicoMenu(idMenu)

    If Left$(chiave, 6) = "ZZZZZZ" Then
        Err.Raise vbObjectError + 8501, , _
            "Gerarchia del menu non valida."
    End If

    filtro = _
        "[ChiaveOrdine] = '" & chiave & "' " & _
        "OR [ChiaveOrdine] Like '" & chiave & ".*'"

    Me.Filter = filtro
    Me.FilterOn = True

    Exit Sub

GestioneErrore:

    MsgBox "Errore filtro menu:" & vbCrLf & _
           Err.Number & " - " & _
           Err.Description, vbExclamation

End Sub

' ========================================================
' RIPRISTINO ELENCO COMPLETO
' ========================================================

Private Sub cmdMostraTutti_Click()

    On Error GoTo GestioneErrore

    Me.cboMenuPrincipale = Null
    Me.FilterOn = False

    Exit Sub

GestioneErrore:

    MsgBox "Errore ripristino elenco:" & vbCrLf & _
           Err.Number & " - " & _
           Err.Description, vbExclamation

End Sub


' ============================================================
' DETTAGLIO VOCE MENU SELEZIONATA
'
' Aggiorna il dettaglio e l'evidenziazione della riga.
' Durante una modifica impedisce di cambiare record.
' ============================================================

Private Sub Form_Current()

    On Error GoTo GestioneErrore

    Dim rsPosizione As Object
    Dim idCorrente As Long
    Dim numeroErrore As Long
    Dim descrizioneErrore As String

    ' Evita chiamate ricorsive durante il riposizionamento.
    If mRipristinoRecord Then Exit Sub

    If Me.NewRecord Then
        idCorrente = 0
    Else
        idCorrente = CLng(Nz(Me!txtIDMenu.Value, 0))
    End If

    ' Se è in corso una modifica, non consentire
    ' il passaggio a una voce diversa.
    If mInModifica Then

        If idCorrente <> mIDInModifica Then

            Set rsPosizione = Me.RecordsetClone
            rsPosizione.FindFirst "ID=" & mIDInModifica

            If rsPosizione.NoMatch Then
                Err.Raise vbObjectError + 8603, , _
                    "Impossibile ritrovare la voce in modifica."
            End If

            mRipristinoRecord = True
            Me.Bookmark = rsPosizione.Bookmark
            mRipristinoRecord = False

            rsPosizione.Close
            Set rsPosizione = Nothing

        End If

        Exit Sub

    End If

    ' Aggiorna l'ID utilizzato per evidenziare
    ' il record corrente nella maschera continua.
    If idCorrente = 0 Then
        Me!txtIDCorrente.Value = Null
    Else
        Me!txtIDCorrente.Value = idCorrente
    End If

    ' Aggiorna le tre schede del dettaglio.
    Call AggiornaDettaglioVoceMenu

    Me.Repaint

    Exit Sub

GestioneErrore:

    numeroErrore = Err.Number
    descrizioneErrore = Err.Description

    On Error Resume Next

    mRipristinoRecord = False

    If Not rsPosizione Is Nothing Then
        rsPosizione.Close
    End If

    Set rsPosizione = Nothing

    On Error GoTo 0

    MsgBox "Errore nella selezione della voce:" & _
           vbCrLf & numeroErrore & " - " & descrizioneErrore, _
           vbExclamation

End Sub


Private Sub AggiornaDettaglioVoceMenu()

    On Error GoTo GestioneErrore

    Const DB_OPEN_SNAPSHOT As Long = 4

    Dim rs As Object
    Dim idVoce As Long
    Dim tipoControllo As Long

    ' Azzera i valori precedentemente visualizzati.
    Call SvuotaDettaglioVoceMenu

    If Me.NewRecord Then Exit Sub
    If IsNull(Me!txtIDMenu.Value) Then Exit Sub

    idVoce = CLng(Me!txtIDMenu.Value)

    ' Lettura unica di tutte le proprietà.
    Set rs = CurrentDb.OpenRecordset( _
        "SELECT ID, IDPadre, Caption, " & _
        "TipoControlloCodice, OnAction, TooltipText, " & _
        "TagNuovo, TagOriginale, " & _
        "OrdineVisualizzazione, " & _
        "BeginGroup, SoloInManutenzione, " & _
        "RichiedeManifestazione " & _
        "FROM TabMenuLegacyConfig " & _
        "WHERE ID=" & idVoce, _
        DB_OPEN_SNAPSHOT)

    If rs.EOF Then
        Err.Raise vbObjectError + 8601, , _
            "Voce menu non trovata. ID=" & idVoce
    End If

    ' =====================================================
    ' SCHEDA GENERALE
    ' =====================================================

    Me!txtDetCaption.Value = Nz(rs!Caption, "")

    tipoControllo = CLng(Nz( _
        rs!TipoControlloCodice, 0))

    Select Case tipoControllo

        Case 1
            Me!txtDetTipo.Value = "Comando"

        Case 10
            If IsNull(rs!IdPadre) Then
                Me!txtDetTipo.Value = "Menu principale"
            Else
                Me!txtDetTipo.Value = "Sottomenu"
            End If

        Case Else
            Me!txtDetTipo.Value = _
                "Altro (" & tipoControllo & ")"

    End Select

    Me!txtDetAzione.Value = Nz(rs!onAction, "")
    Me!txtDetTooltip.Value = Nz(rs!TooltipText, "")

    Me!chkDetBeginGroup.Value = _
        CBool(Nz(rs!beginGroup, False))

    ' =====================================================
    ' SCHEDA CONDIZIONI
    ' =====================================================

    Me!chkDetManutenzione.Value = _
        CBool(Nz(rs!SoloInManutenzione, False))

    Me!chkDetManifestazione.Value = _
        CBool(Nz(rs!RichiedeManifestazione, False))

    ' =====================================================
    ' SCHEDA TECNICA
    ' =====================================================

    Me!txtDetID.Value = rs!Id

    ' Nome della voce padre
    If IsNull(rs!IdPadre) Then
        Me!txtDetMenuPadre.Value = _
            "(Menu principale)"
    Else
        Me!txtDetMenuPadre.Value = Nz( _
            DLookup( _
                "Caption", _
                "TabMenuLegacyConfig", _
                "ID=" & CLng(rs!IdPadre)), _
            "(Voce padre non trovata)")
    End If

    ' Posizione della voce nel menu padre
    Me!txtDetOrdine.Value = _
        rs!OrdineVisualizzazione
        Me!txtDetTag.Value = Nz(rs!TagNuovo, "")

    Me!txtDetTagOriginale.Value = _
        Nz(rs!tagOriginale, "")

    rs.Close
    Set rs = Nothing

    Exit Sub

GestioneErrore:

    Dim numeroErrore As Long
    Dim descrizioneErrore As String

    numeroErrore = Err.Number
    descrizioneErrore = Err.Description

    On Error Resume Next

    If Not rs Is Nothing Then rs.Close

    Call SvuotaDettaglioVoceMenu

    On Error GoTo 0

    MsgBox "Errore aggiornamento dettaglio menu:" & _
           vbCrLf & "ID: " & idVoce & _
           vbCrLf & numeroErrore & _
           " - " & descrizioneErrore, _
           vbExclamation

End Sub


' ============================================================
' PULIZIA DEL PANNELLO
' ============================================================


Private Sub SvuotaDettaglioVoceMenu()

    ' =====================================================
    ' SCHEDA GENERALE
    ' =====================================================

    Me!txtDetCaption.Value = Null
    Me!txtDetTipo.Value = Null
    Me!txtDetAzione.Value = Null
    Me!txtDetTooltip.Value = Null

    Me!chkDetBeginGroup.Value = False

    ' =====================================================
    ' SCHEDA CONDIZIONI
    ' =====================================================

    Me!chkDetManutenzione.Value = False
    Me!chkDetManifestazione.Value = False

    ' =====================================================
    ' SCHEDA TECNICA
    ' =====================================================

    Me!txtDetID.Value = Null
    Me!txtDetMenuPadre.Value = Null
    Me!txtDetOrdine.Value = Null
    Me!txtDetTag.Value = Null
    Me!txtDetTagOriginale.Value = Null

End Sub
Private Sub ImpostaModalitaModifica(ByVal attiva As Boolean)

    ' =============================================
    ' SCHEDA GENERALE
    ' =============================================

    Me!txtDetCaption.Locked = Not attiva
    Me!txtDetTooltip.Locked = Not attiva
    Me!chkDetBeginGroup.Locked = Not attiva

    ' =============================================
    ' SCHEDA CONDIZIONI
    ' =============================================

    Me!chkDetManutenzione.Locked = Not attiva
    Me!chkDetManifestazione.Locked = Not attiva

    ' =============================================
    ' PULSANTI
    ' =============================================

    ' I pulsanti sono mutuamente esclusivi.
    Me!cmdModificaVoce.Enabled = Not attiva
    Me!cmdSalvaVoce.Enabled = attiva
    Me!cmdAnnullaModifica.Enabled = attiva

    ' =============================================
    ' NAVIGAZIONE E FILTRI
    ' =============================================

    Me!cboMenuPrincipale.Enabled = Not attiva
    Me!cmdMostraTutti.Enabled = Not attiva

    Me!txtDetAzione.Locked = Not (attiva And mNuovaVoce)

End Sub

Private Sub cmdModificaVoce_Click()

    If mInModifica Then Exit Sub

    If Me.NewRecord Then Exit Sub
    If IsNull(Me!txtIDMenu.Value) Then Exit Sub

    mIDInModifica = CLng(Me!txtIDMenu.Value)
    mInModifica = True

    ImpostaModalitaModifica True

    Me!txtDetCaption.SetFocus

End Sub
Private Sub SalvaModificaVoce()
    On Error GoTo GestioneErrore

    Const DB_OPEN_DYNASET As Long = 2
    Dim db As Object, rs As Object, rsPosizione As Object
    Dim nuovaCaption As String, nuovoTooltip As String
    Dim nuovoBeginGroup As Boolean, nuovaManutenzione As Boolean
    Dim nuovaManifestazione As Boolean, modificato As Boolean
    Dim idSalvato As Long, numeroErrore As Long, descrizioneErrore As String

    If mNuovaVoce Then
        MsgBox "Il salvataggio delle nuove voci " & _
               "non e' ancora abilitato.", vbInformation
        Exit Sub
    End If

    If Not mInModifica Then Exit Sub
    idSalvato = mIDInModifica

    nuovaCaption = Trim$(Nz(Me!txtDetCaption.Value, ""))
    nuovoTooltip = Nz(Me!txtDetTooltip.Value, "")
    nuovoBeginGroup = CBool(Nz(Me!chkDetBeginGroup.Value, False))
    nuovaManutenzione = CBool(Nz(Me!chkDetManutenzione.Value, False))
    nuovaManifestazione = CBool(Nz(Me!chkDetManifestazione.Value, False))

    If Len(nuovaCaption) = 0 Then
        MsgBox "La descrizione non puo' essere vuota.", vbExclamation
        Me!txtDetCaption.SetFocus
        Exit Sub
    End If

    Set db = CurrentDb
    Set rs = db.OpenRecordset( _
        "SELECT * FROM TabMenuLegacyConfig WHERE ID=" & idSalvato, _
        DB_OPEN_DYNASET)

    If rs.EOF Then
        Err.Raise vbObjectError + 8602, , _
            "Voce non trovata. ID=" & idSalvato
    End If

    modificato = _
        (StrComp(Nz(rs!Caption, ""), nuovaCaption, vbBinaryCompare) <> 0) Or _
        (StrComp(Nz(rs!TooltipText, ""), nuovoTooltip, vbBinaryCompare) <> 0) Or _
        (CBool(Nz(rs!beginGroup, False)) <> nuovoBeginGroup) Or _
        (CBool(Nz(rs!SoloInManutenzione, False)) <> nuovaManutenzione) Or _
        (CBool(Nz(rs!RichiedeManifestazione, False)) <> nuovaManifestazione)

    If modificato Then
        rs.Edit
        rs!Caption = nuovaCaption
        rs!TooltipText = nuovoTooltip
        rs!beginGroup = nuovoBeginGroup
        rs!SoloInManutenzione = nuovaManutenzione
        rs!RichiedeManifestazione = nuovaManifestazione
        rs!DaGestire = True
        rs.Update
    End If

    rs.Close
    Set rs = Nothing

    mInModifica = False
    mIDInModifica = 0
    ImpostaModalitaModifica False
    Me.Requery

    Set rsPosizione = Me.RecordsetClone
    rsPosizione.FindFirst "ID=" & idSalvato
    If Not rsPosizione.NoMatch Then
        Me.Bookmark = rsPosizione.Bookmark
    End If
    rsPosizione.Close
    Set rsPosizione = Nothing

    AggiornaDettaglioVoceMenu

    If modificato Then
        MsgBox "Modifiche salvate. Voce contrassegnata DaGestire.", vbInformation
    Else
        MsgBox "Nessuna modifica rilevata.", vbInformation
    End If
    Exit Sub

GestioneErrore:
    numeroErrore = Err.Number
    descrizioneErrore = Err.Description
    On Error Resume Next
    If Not rs Is Nothing Then
        If rs.EditMode <> 0 Then rs.CancelUpdate
        rs.Close
    End If
    If Not rsPosizione Is Nothing Then rsPosizione.Close
    Set rs = Nothing
    Set rsPosizione = Nothing
    Set db = Nothing
    On Error GoTo 0
    MsgBox "Errore durante il salvataggio: " & _
        numeroErrore & " - " & descrizioneErrore, vbExclamation
End Sub


Private Sub cmdAnnullaModifica_Click()

    If Not mInModifica Then Exit Sub

    mNuovaVoce = False
    mInModifica = False
    mIDInModifica = 0

    ImpostaControlliNuovaVoce False
    ImpostaModalitaModifica False

    AggiornaDettaglioVoceMenu

End Sub

Private Sub Form_Unload(Cancel As Integer)

    If Not mInModifica Then Exit Sub

    If MsgBox( _
        "È presente una modifica non salvata." & vbCrLf & _
        "Vuoi chiudere la maschera perdendo le modifiche?", _
        vbQuestion + vbYesNo + vbDefaultButton2, _
        "Gestione menu") = vbNo Then

        Cancel = True

    End If

End Sub

Private Sub ImpostaControlliNuovaVoce( _
    ByVal nuovaVoce As Boolean)

    ' SCHEDA GENERALE
    Me!txtDetTipo.Visible = Not nuovaVoce
    Me!cboNuovoTipo.Visible = nuovaVoce

    ' SCHEDA TECNICA
    Me!txtDetMenuPadre.Visible = Not nuovaVoce
    Me!cboNuovoMenuPadre.Visible = nuovaVoce

    ' Le due combinazioni sono utilizzabili
    ' soltanto durante un nuovo inserimento.
    Me!cboNuovoTipo.Enabled = nuovaVoce
    Me!cboNuovoMenuPadre.Enabled = nuovaVoce

End Sub

Private Sub CaricaMenuPadriDisponibili()

    Me!cboNuovoMenuPadre.RowSourceType = "Table/Query"

    Me!cboNuovoMenuPadre.RowSource = _
        "SELECT ID, " & _
        "Replace([Caption],'&','') AS NomeMenu " & _
        "FROM TabMenuLegacyConfig " & _
        "WHERE TipoControlloCodice=10 " & _
        "AND TagNuovo Is Not Null " & _
        "AND (StatoVoce Is Null " & _
        "OR StatoVoce='ATTIVA') " & _
        "ORDER BY Livello, OrdineVisualizzazione, ID;"

    Me!cboNuovoMenuPadre.Requery

End Sub

Private Sub cmdNuovaVoce_Click()

    On Error GoTo GestioneErrore

    If mInModifica Or mNuovaVoce Then Exit Sub

    If Me.NewRecord Then
        MsgBox "Selezionare prima una voce del menu.", _
               vbExclamation
        Exit Sub
    End If

    ' Conserva il record corrente come riferimento.
    mIDInModifica = CLng(Me!txtIDMenu.Value)

    mNuovaVoce = True
    mInModifica = True

    CaricaMenuPadriDisponibili

    ' Prepara le schede per il nuovo comando.
    ImpostaModalitaModifica True
    ImpostaControlliNuovaVoce True

    Me!txtDetCaption.Value = Null
    Me!txtDetTooltip.Value = Null
    Me!txtDetAzione.Value = Null

    Me!chkDetBeginGroup.Value = False
    Me!chkDetManutenzione.Value = False
    Me!chkDetManifestazione.Value = False

    Me!cboNuovoTipo.Value = 1

    ' Propone il padre della voce selezionata.
    Me!cboNuovoMenuPadre.Value = _
        Me!cboNuovoMenuPadre.ItemData(0)

    AggiornaOrdineNuovaVoce

    Me!txtDetCaption.SetFocus

    Exit Sub

GestioneErrore:

    MsgBox "Errore preparazione nuova voce:" & _
           vbCrLf & Err.Number & " - " & _
           Err.Description, vbExclamation

End Sub
' ============================================================
' 1. RINOMINA la procedura ESISTENTE (senza cambiare il corpo):
'    Private Sub cmdSalvaVoce_Click()
' diventa:
'    Private Sub SalvaModificaVoce()
' N.B. dentro il corpo non modificare la logica gia' collaudata.
'
' 2. AGGIUNGI questo nuovo evento:
Private Sub cmdSalvaVoce_Click()
    If Not mInModifica Then Exit Sub
    If mNuovaVoce Then
        SalvaNuovaVoce
    Else
        SalvaModificaVoce
    End If
End Sub

' 3. AGGIUNGI questa nuova procedura nel modulo della maschera:
Private Sub SalvaNuovaVoce()
    On Error GoTo ErroreNuovaVoce
    Dim nuovoID As Long
    Dim padre As Variant, Tipo As Variant
    Dim r As Object
    Dim nErr As Long, dErr As String

    If Not mInModifica Or Not mNuovaVoce Then Exit Sub
    padre = Me!cboNuovoMenuPadre.Value
    Tipo = Me!cboNuovoTipo.Value
    If IsNull(padre) Or IsNull(Tipo) Then
        MsgBox "Selezionare tipo e menu padre.", vbExclamation
        Exit Sub
    End If

    nuovoID = InserisciNuovaVoceMenu( _
        CLng(padre), CLng(Tipo), _
        CStr(Nz(Me!txtDetCaption.Value, "")), _
        CStr(Nz(Me!txtDetAzione.Value, "")), _
        CStr(Nz(Me!txtDetTooltip.Value, "")), _
        CBool(Nz(Me!chkDetBeginGroup.Value, False)), _
        CBool(Nz(Me!chkDetManutenzione.Value, False)), _
        CBool(Nz(Me!chkDetManifestazione.Value, False)))

    ' Il record e' stato salvato: lasciare la modalita' di inserimento.
    mNuovaVoce = False
    mInModifica = False
    mIDInModifica = 0
    ImpostaControlliNuovaVoce False
    ImpostaModalitaModifica False

    ' Ricarica l'elenco, rimuovendo temporaneamente l'eventuale filtro.
    Me.FilterOn = False
    Me!cboMenuPrincipale.Value = Null
    Me.Requery
    Set r = Me.RecordsetClone
    r.FindFirst "ID=" & nuovoID
    If Not r.NoMatch Then Me.Bookmark = r.Bookmark
    r.Close
    Set r = Nothing
    AggiornaDettaglioVoceMenu

    MsgBox "Voce registrata in configurazione: ID=" & nuovoID & vbCrLf & _
        "Stato NUOVA, DaGestire=Sì." & vbCrLf & _
        "Non applicare ancora alla CommandBar.", vbInformation
    Exit Sub

ErroreNuovaVoce:
    nErr = Err.Number: dErr = Err.Description
    On Error Resume Next
    If Not r Is Nothing Then r.Close
    On Error GoTo 0
    MsgBox "Inserimento non completato: " & nErr & " - " & dErr, vbExclamation
End Sub

' 4. In ImpostaModalitaModifica inserisci l'unica riga seguente
'    Me!txtDetAzione.Locked = Not (attiva And mNuovaVoce)
'
' 5. NON chiamare ApplicaConfigurazioneMenuLegacy finche' il
'    gestore non supportera' i record con StatoVoce=NUOVA.

Private Sub AggiornaOrdineNuovaVoce()

    If Not mNuovaVoce Then Exit Sub

    If IsNull(Me!cboNuovoMenuPadre.Value) Then
        Me!txtDetOrdine.Value = Null
        Exit Sub
    End If

    Me!txtDetOrdine.Value = _
        CLng(Nz(DMax( _
            "OrdineVisualizzazione", _
            "TabMenuLegacyConfig", _
            "IDPadre=" & CLng(Me!cboNuovoMenuPadre.Value) & _
            " AND (StatoVoce Is Null " & _
            "OR StatoVoce<>'DISMESSA')"), 0)) + 1

End Sub
' INCOLLARE NEL MODULO DELLA MASCHERA GestioneMenuApplicativo
' Le procedure usano il modulo modRiordinoMenuApplicativo.

Private Sub cmdSpostaSu_Click()
    SpostaVoceCorrente -1
End Sub

Private Sub cmdSpostaGiu_Click()
    SpostaVoceCorrente 1
End Sub

Private Sub SpostaVoceCorrente(ByVal direzione As Long)
    On Error GoTo EH
    Dim idCorrente As Long
    Dim rsPos As Object
    Dim mosso As Boolean
    Dim n As Long, d As String

    If mInModifica Or mNuovaVoce Then
        MsgBox "Terminare prima la modifica o l'inserimento.", vbExclamation
        Exit Sub
    End If
    If Me.NewRecord Or IsNull(Me!txtIDMenu.Value) Then Exit Sub
    idCorrente = CLng(Me!txtIDMenu.Value)
    mosso = SpostaVoceMenu(idCorrente, direzione)
    If Not mosso Then
        MsgBox "La voce e' gia' all'estremita' del menu.", vbInformation
        Exit Sub
    End If
    Me.Requery
    Set rsPos = Me.RecordsetClone
    rsPos.FindFirst "ID=" & idCorrente
    If Not rsPos.NoMatch Then Me.Bookmark = rsPos.Bookmark
    rsPos.Close: Set rsPos = Nothing
    AggiornaDettaglioVoceMenu
    Me.Repaint
    MsgBox "Nuovo ordine salvato nella tabella. Premi Verifica modifiche, poi Applica modifiche.", vbInformation
    Exit Sub
EH:
    n = Err.Number: d = Err.Description
    On Error Resume Next
    If Not rsPos Is Nothing Then rsPos.Close
    On Error GoTo 0
    MsgBox "Spostamento interrotto: " & n & " - " & d, vbExclamation
End Sub
