Attribute VB_Name = "modDBMMenuInstallaDBMaster"
Option Compare Database
Option Explicit
' =============================================================================
' modDBMMenuInstallaDBMaster   (MODULO TEMPORANEO - 19/12/2026)
'
' SCOPO
'   Porta DBMaster sulla gestione del menu da tabella usata in DBMeeting
'   (moduli comuni modDBMGestioneMenu, modDBMMenuStruttura, modDBMEditorMenu
'   e maschera DBMGestioneMenu). Converte la tabella TabMenuLegacyConfig dal
'   vecchio formato di DBMaster al formato "struttura v2" di DBMeeting.
'   Dopo l'installazione riuscita e il collaudo questo modulo si puo'
'   eliminare (poi Export), come i moduli temporanei di pulizia.
'
' COME SI USA (finestra Immediata, Ctrl+G), con la manutenzione ATTIVA
' (Ctrl+Shift+M da Inizio) e la maschera Gestione menu chiusa:
'   1) MenuDBMaster_Verifica
'        Solo analisi: confronta tabella e barra reale e scrive il piano in
'        C:\Master\Log\MenuDBMaster_Installazione_AAAAMMGG_hhmmss.txt.
'        Non modifica niente.
'   2) MenuDBMaster_Installa
'        Fa la copia della tabella (TabMenuLegacyConfig_PreDBM_<data>),
'        aggiunge i campi mancanti, riscrive le righe dalla barra reale,
'        aggiunge la voce Utility > "Gestione menu", imposta la proprieta'
'        DBMMenuSchemaVersion = 2 e lancia la verifica del nuovo motore.
'   3) MenuDBMaster_RimuoviVecchiaGestione
'        Dopo il collaudo: elimina i 6 vecchi moduli del menu, la vecchia
'        maschera GestioneMenuApplicativo e la query qryVistaGerarchicaMenu.
'   4) MenuDBMaster_VociPubblicazioneWebV2
'        Solo dopo aver importato modPubblicazioneWeb: aggiunge in Risultati
'        le 4 voci della pubblicazione online v2 e le applica alla barra.
'   In emergenza, prima del punto 3:
'      MenuDBMaster_Annulla
'        Rimette la tabella dalla copia, toglie la voce "Gestione menu" e la
'        proprieta' DBMMenuSchemaVersion: torna attiva la vecchia gestione
'        (ma i nuovi richiami in Inizio/ImpostaLocalitaMeeting/modManutenzione
'        restano: per tornare indietro del tutto usare il backup dell'export).
'
' REGOLE DELLA CONVERSIONE (la barra reale e' la verita')
'   - ogni controllo della barra viene abbinato alla sua riga per Tag
'     (TagNuovo/TagVoce); i controlli senza Tag (menu File, Apri, Esci) per
'     didascalia e padre;
'   - le righe abbinate diventano ATTIVA con posizione, padre, ordine,
'     didascalia, azione e suggerimento letti dalla barra;
'   - le righe non abbinate (dismesse o vuote) diventano ELIMINATA (restano
'     come storico);
'   - un controllo senza riga riceve una riga nuova (segnalato nel log);
'   - regole dinamiche: DaGestire = True per le voci "Richiede localita'",
'     "Solo in manutenzione" e quelle con una regola del programma; queste
'     voci vengono NASCOSTE quando non disponibili (come faceva DBMaster);
'   - le eccezioni prima scritte nel codice diventano regole di tabella:
'     Anagrafiche > Gruppi Categorie, Localita' > Modifica dettaglio orari,
'     Importa / Visualizza-Modifica / Reset Punti Base -> Richiede localita';
'     Esporta Dati Fin (solo FIN) -> regola DBMMenuRegolaApplicativa.
'
' Solo late binding. Tipi Office: 1 = comando, 10 = menu a tendina.
' =============================================================================

Private Const TABELLA_MENU As String = "TabMenuLegacyConfig"
' Tag del menu Utility, dove va la voce "Gestione menu".
Private Const TAG_MENU_UTILITY As String = "mnuDBN0109"
' Tag del menu Risultati, dove vanno le voci della pubblicazione web v2.
Private Const TAG_MENU_RISULTATI As String = "mnuDBN0037"
' Voci che prima erano rese visibili "solo con localita'" da codice fisso
' (modVisibilitaMenuApplicativo): diventano RichiedeManifestazione = True.
Private Const TAG_SOLO_CON_LOCALITA As String = "|MNUDBN0005|MNUDBN0006|MNUDBN0007|MNUDBN0008|MNUDBN0017|"
' Voci governate da DBMMenuRegolaApplicativa (modCostantiApplicativo).
Private Const TAG_REGOLA_PROGRAMMA As String = "|MNUDBN0099|"

' Campi del formato v2 che il vecchio formato di DBMaster non ha.
Private Const CAMPI_NUOVI As String = _
    "VisibileRilevato:YESNO|AbilitatoRilevato:YESNO|AzioneManutenzione:TEXT(30)|" & _
    "CaptionNuova:TEXT(255)|PercorsoIndici:TEXT(255)|VisibileBase:YESNO|AbilitatoBase:YESNO"

' Stato del lavoro, condiviso tra le procedure private.
Private mLog As String              ' percorsoCtl del file di log
Private mBloccanti As Long          ' problemi che impediscono l'installazione
Private mAvvisi As Long             ' segnalazioni non bloccanti
Private mRighe As Object            ' ID -> Array(campi letti dalla tabella)
Private mUsate As Object            ' ID delle righe gia' abbinate
Private mPiano As Collection        ' un elemento per controllo della barra

' Posizioni nell'array di una riga della tabella (mRighe)
Private Const R_CAPTION As Long = 0
Private Const R_TAGNUOVO As Long = 1
Private Const R_TAGVOCE As Long = 2
Private Const R_STATO As Long = 3
Private Const R_TIPO As Long = 4
Private Const R_MANIF As Long = 5
Private Const R_MANUT As Long = 6
Private Const R_PADRE As Long = 7

' Posizioni nell'array di un elemento del piano (mPiano)
Private Const P_PERCORSO As Long = 0      ' PercorsoIndici, es. "4.10.2"
Private Const P_PERCORSOPADRE As Long = 1 ' PercorsoIndici del padre ("" = barra)
Private Const P_ID As Long = 2            ' ID riga abbinata (0 = riga nuova)
Private Const P_INDICE As Long = 3
Private Const P_POPUP As Long = 4         ' PercorsoPopup (didascalie dei menu padre)
Private Const P_CAPTION As Long = 5
Private Const P_AZIONE As Long = 6
Private Const P_TOOLTIP As Long = 7
Private Const P_GRUPPO As Long = 8
Private Const P_TIPO As Long = 9
Private Const P_TAG As Long = 10
Private Const P_VISIBILE As Long = 11
Private Const P_ABILITATO As Long = 12

' =============================================================================
' PROCEDURE DA LANCIARE
' =============================================================================

' Analisi senza modifiche: scrive il piano nel log.
Public Sub MenuDBMaster_Verifica()
    Call Converti(False)
End Sub

' Installazione vera (chiede conferma).
Public Sub MenuDBMaster_Installa()
    If MsgBox("Convertire il menu di DBMaster alla gestione da tabella di DBMeeting?" & vbCrLf & vbCrLf & _
        "Prima viene fatta una copia della tabella TabMenuLegacyConfig." & vbCrLf & _
        "Consigliato: aver lanciato prima MenuDBMaster_Verifica e letto il log.", _
        vbQuestion Or vbYesNo Or vbDefaultButton2, "Installazione menu") <> vbYes Then Exit Sub
    Call Converti(True)
End Sub

' =============================================================================
' CONVERSIONE
' =============================================================================
Private Sub Converti(ByVal esegui As Boolean)
    Dim db As Object, ws As Object, rs As Object, barra As Object
    Dim elemento As Variant, chiave As Variant, mappa As Object
    Dim nomeCopia As String, transazione As Boolean, idRiga As Long, idGenitore As Long
    Dim ctlEditor As Object, ctlUtility As Object, editorAggiunto As Boolean
    Dim tagRiga As String, conLocalita As Boolean, conManutenzione As Boolean, gestita As Boolean
    Dim Numero As Long, descrErrore As String

    On Error GoTo errore
    mBloccanti = 0
    mAvvisi = 0
    ApriLog IIf(esegui, "INSTALLAZIONE", "VERIFICA (nessuna modifica)")

    ' --- Requisiti --------------------------------------------------------
    If Not DBMMenuManutenzioneAttiva() Then Err.Raise vbObjectError + 9701, , _
        "Attivare prima la manutenzione (Ctrl+Shift+M dalla maschera Inizio)."
    If CurrentProject.AllForms(DBM_NOME_EDITOR_MENU).IsLoaded Then Err.Raise vbObjectError + 9702, , _
        "Chiudere la maschera Gestione menu."
    If DBMMenuSchemaStruttura() Then
        Scrivi "La gestione strutturale risulta GIA' installata (DBMMenuSchemaVersion = 2): niente da fare."
        MsgBox "La gestione del menu da tabella e' gia' installata." & vbCrLf & mLog, vbInformation
        Exit Sub
    End If

    Set db = CurrentDb
    Set barra = Application.CommandBars(NOME_BARRA_MENU)

    ' --- 1. Campi mancanti ------------------------------------------------
    Scrivi ""
    Scrivi "1) CAMPI DELLA TABELLA"
    Call ControllaCampi(db, False)

    ' --- 2. Lettura della tabella ----------------------------------------
    Scrivi ""
    Scrivi "2) LETTURA DELLA TABELLA " & TABELLA_MENU
    Call LeggiRighe(db)

    ' --- 3. Abbinamento barra <-> righe ------------------------------------
    Scrivi ""
    Scrivi "3) ABBINAMENTO DEI CONTROLLI DELLA BARRA '" & NOME_BARRA_MENU & "'"
    Set mUsate = CreateObject("Scripting.Dictionary")
    Set mPiano = New Collection
    Call EsploraBarra(barra.Controls, "", "", "", 0)

    ' --- 4. Righe senza controllo -> ELIMINATA ----------------------------
    Scrivi ""
    Scrivi "4) RIGHE SENZA CONTROLLO NELLA BARRA (diventano ELIMINATA)"
    For Each chiave In mRighe.Keys
        If Not mUsate.Exists(CStr(chiave)) Then
            elemento = mRighe.Item(chiave)
            If UCase$(CStr(elemento(R_STATO))) = "DISMESSA" Or Len(CStr(elemento(R_CAPTION))) = 0 Then
                Scrivi "   ID " & chiave & " [" & elemento(R_STATO) & "] " & elemento(R_CAPTION)
            Else
                Avviso "ID " & chiave & " '" & elemento(R_CAPTION) & "' (Tag " & elemento(R_TAGNUOVO) & _
                    ") non e' nella barra: diventa ELIMINATA."
            End If
        End If
    Next chiave

    ' --- 5. Voce "Gestione menu" ----------------------------------------
    Scrivi ""
    Scrivi "5) VOCE 'GESTIONE MENU'"
    Set ctlEditor = barra.FindControl(, , DBM_TAG_EDITOR_MENU, , True)
    If ctlEditor Is Nothing Then
        Set ctlUtility = barra.FindControl(10, , TAG_MENU_UTILITY, , True)
        If ctlUtility Is Nothing Then
            Bloccante "Menu Utility (Tag " & TAG_MENU_UTILITY & ") non trovato: non so dove mettere 'Gestione menu'."
        Else
            Scrivi "   Da aggiungere in fondo al menu '" & ctlUtility.Caption & "' (solo in manutenzione)."
        End If
    Else
        Scrivi "   Gia' presente nella barra."
    End If

    Scrivi ""
    Scrivi "RIEPILOGO: controlli nella barra " & mPiano.Count & " | righe in tabella " & mRighe.Count & _
        " | bloccanti " & mBloccanti & " | avvisi " & mAvvisi

    If mBloccanti > 0 Then
        Scrivi "INSTALLAZIONE NON POSSIBILE: correggere i problemi bloccanti."
        MsgBox "Ci sono " & mBloccanti & " problemi bloccanti: vedere il log." & vbCrLf & mLog, vbExclamation
        Exit Sub
    End If
    If Not esegui Then
        Scrivi "VERIFICA COMPLETATA. Nessuna modifica fatta."
        MsgBox "Verifica completata senza problemi bloccanti (avvisi: " & mAvvisi & ")." & vbCrLf & _
            "Nessuna modifica fatta. Log:" & vbCrLf & mLog, vbInformation
        Exit Sub
    End If

    ' ======================= ESECUZIONE ===================================
    Scrivi ""
    Scrivi "ESECUZIONE"

    ' a) Copia di sicurezza della tabella (resta nel database).
    nomeCopia = TABELLA_MENU & "_PreDBM_" & Format$(Now, "yyyymmdd_hhnnss")
    db.Execute "SELECT * INTO [" & nomeCopia & "] FROM [" & TABELLA_MENU & "]", 128
    Scrivi "   Copia della tabella: " & nomeCopia
    ScriviProprieta db, "DBMMenuCopiaPreInstallazione", nomeCopia

    ' b) Campi mancanti.
    Call ControllaCampi(db, True)

    ' c) Voce "Gestione menu" nella barra (prima della transazione: se la
    '    transazione fallisce viene tolta).
    If ctlEditor Is Nothing Then
        Set ctlEditor = ctlUtility.Controls.Add(1, , , , False)
        ctlEditor.Caption = "Gestione menu"
        ctlEditor.onAction = "=DBMMenuApriGestione()"
        ctlEditor.TooltipText = "Gestione del menu (solo in manutenzione)"
        ctlEditor.tag = DBM_TAG_EDITOR_MENU
        ctlEditor.BeginGroup = True
        editorAggiunto = True
        Scrivi "   Aggiunta la voce 'Gestione menu' in " & ctlUtility.Caption
        ' Rilegge il menu Utility per avere la voce nel piano con la sua posizione.
        Call AggiungiAlPiano(ctlEditor, ctlUtility)
    End If

    ' d) Scrittura della tabella in una transazione.
    Set ws = DBEngine.Workspaces(0)
    Set mappa = CreateObject("Scripting.Dictionary")   ' PercorsoIndici -> ID
    ws.BeginTrans
    transazione = True
    For Each elemento In mPiano
        idRiga = CLng(elemento(P_ID))
        If Len(CStr(elemento(P_PERCORSOPADRE))) = 0 Then
            idGenitore = 0
        Else
            idGenitore = CLng(mappa.Item(CStr(elemento(P_PERCORSOPADRE))))
        End If
        tagRiga = UCase$(CStr(elemento(P_TAG)))
        If idRiga > 0 Then
            Set rs = db.OpenRecordset("SELECT * FROM [" & TABELLA_MENU & "] WHERE ID=" & idRiga, 2)
            rs.Edit
            conLocalita = CBool(Nz(rs!RichiedeManifestazione, False))
            conManutenzione = CBool(Nz(rs!SoloInManutenzione, False))
        Else
            Set rs = db.OpenRecordset(TABELLA_MENU, 2)
            rs.AddNew
            conLocalita = False
            conManutenzione = False
        End If
        If InStr(1, TAG_SOLO_CON_LOCALITA, "|" & tagRiga & "|") > 0 Then conLocalita = True
        If tagRiga = UCase$(DBM_TAG_EDITOR_MENU) Then
            conManutenzione = True
            rs!TagOriginale = DBM_TAG_EDITOR_MENU
        End If
        gestita = conLocalita Or conManutenzione Or (InStr(1, TAG_REGOLA_PROGRAMMA, "|" & tagRiga & "|") > 0)
        rs!nomeBarra = NOME_BARRA_MENU
        rs!StatoVoce = "ATTIVA"
        If idGenitore = 0 Then rs!IdPadre = Null Else rs!IdPadre = idGenitore
        rs!OrdineVisualizzazione = CLng(elemento(P_INDICE))
        rs!indice = CLng(elemento(P_INDICE))
        rs!PercorsoIndici = CStr(elemento(P_PERCORSO))
        rs!percorsoPopup = CStr(elemento(P_POPUP))
        rs!Caption = CStr(elemento(P_CAPTION))
        rs!captionNuova = Null
        If Len(CStr(elemento(P_TAG))) > 0 Then
            rs!TagNuovo = CStr(elemento(P_TAG))
            rs!tagVoce = CStr(elemento(P_TAG))
        Else
            rs!TagNuovo = Null
            rs!tagVoce = Null
        End If
        rs!onAction = CStr(elemento(P_AZIONE))
        rs!TooltipText = Left$(CStr(elemento(P_TOOLTIP)), 255)
        rs!BeginGroup = CBool(elemento(P_GRUPPO))
        rs!TipoControlloCodice = CLng(elemento(P_TIPO))
        rs!VisibileRilevato = CBool(elemento(P_VISIBILE))
        rs!AbilitatoRilevato = CBool(elemento(P_ABILITATO))
        rs!VisibileBase = True
        rs!AbilitatoBase = True
        rs!RichiedeManifestazione = conLocalita
        rs!SoloInManutenzione = conManutenzione
        rs!DaGestire = gestita
        ' DBMaster nasconde (non ingrigisce) le voci non disponibili.
        rs!NascondiSeNonAbilitata = gestita
        rs!AzioneManutenzione = "STATO"
        rs.Update
        If idRiga = 0 Then
            rs.Bookmark = rs.LastModified
            idRiga = CLng(rs!Id)
            Scrivi "   Nuova riga ID " & idRiga & " per " & elemento(P_PERCORSO) & " '" & elemento(P_CAPTION) & "'"
        End If
        rs.Close
        Set rs = Nothing
        mappa.Add CStr(elemento(P_PERCORSO)), idRiga
        mUsate(CStr(idRiga)) = True
    Next elemento
    ' Righe senza controllo: storico.
    For Each chiave In mRighe.Keys
        If Not mUsate.Exists(CStr(chiave)) Then
            db.Execute "UPDATE [" & TABELLA_MENU & "] SET StatoVoce='ELIMINATA', DaGestire=False, " & _
                "AzioneManutenzione='NESSUNA' WHERE ID=" & CLng(chiave), 128
        End If
    Next chiave
    ws.CommitTrans
    transazione = False
    Scrivi "   Tabella riscritta: " & mPiano.Count & " righe attive."

    ' e) Gestione strutturale installata.
    ScriviProprieta db, "DBMMenuSchemaVersion", "2"
    Scrivi "   Proprieta' DBMMenuSchemaVersion = 2"

    ' f) Stato del menu con il nuovo motore.
    Call DBMMenuAggiornaStato
    Call DBMMenuAggiornaInizio
    Scrivi "INSTALLAZIONE COMPLETATA. Segue la verifica del nuovo motore (piano DBMMenu_Piano_*.txt)."

    MsgBox "Installazione completata." & vbCrLf & _
        "Ora parte la verifica del nuovo motore (nessuna modifica alla barra)." & vbCrLf & _
        "Log: " & mLog, vbInformation
    ' g) Verifica completa del nuovo motore (mostra il suo messaggio).
    Call DBMMenuApplicaStruttura(False)
    Exit Sub

errore:
    Numero = Err.Number
    descrErrore = Err.Description
    On Error Resume Next
    If transazione Then ws.Rollback
    If Not rs Is Nothing Then rs.Close
    If editorAggiunto Then ctlEditor.Delete
    Scrivi "ERRORE " & Numero & ": " & descrErrore
    If transazione Then Scrivi "Transazione annullata: la tabella e' come prima (copia comunque presente)."
    On Error GoTo 0
    RegistraEvento "modDBMMenuInstallaDBMaster", "Errore " & Numero & ": " & descrErrore
    MsgBox "Installazione menu interrotta (" & Numero & ")." & vbCrLf & descrErrore & vbCrLf & _
        "Log: " & mLog, vbExclamation
End Sub

' Controlla (e se crea = True aggiunge) i campi del formato v2 mancanti.
Private Sub ControllaCampi(ByVal db As Object, ByVal crea As Boolean)
    Dim tdf As Object, fld As Object, voce As Variant, parti As Variant
    Dim esistenti As Object, mancanti As Long
    Set esistenti = CreateObject("Scripting.Dictionary")
    esistenti.CompareMode = vbTextCompare
    db.TableDefs.Refresh
    Set tdf = db.TableDefs(TABELLA_MENU)
    For Each fld In tdf.Fields
        esistenti(fld.Name) = True
    Next fld
    ' Campi che il motore usa e che devono gia' esserci.
    For Each voce In Split("NomeBarra|PercorsoPopup|Caption|Indice|TipoControlloCodice|TagOriginale|TagVoce|TagNuovo|" & _
        "OnAction|TooltipText|BeginGroup|DaGestire|RichiedeManifestazione|SoloInManutenzione|" & _
        "NascondiSeNonAbilitata|IDPadre|OrdineVisualizzazione|StatoVoce", "|")
        If Not esistenti.Exists(CStr(voce)) Then Bloccante "Campo mancante non previsto: " & voce
    Next voce
    For Each voce In Split(CAMPI_NUOVI, "|")
        parti = Split(CStr(voce), ":")
        If Not esistenti.Exists(CStr(parti(0))) Then
            mancanti = mancanti + 1
            If crea Then
                db.Execute "ALTER TABLE [" & TABELLA_MENU & "] ADD COLUMN [" & parti(0) & "] " & parti(1), 128
                Scrivi "   Aggiunto campo " & parti(0) & " " & parti(1)
            Else
                Scrivi "   Da aggiungere: " & parti(0) & " " & parti(1)
            End If
        End If
    Next voce
    If mancanti = 0 Then Scrivi "   Tutti i campi sono presenti."
    If crea Then db.TableDefs.Refresh
End Sub

' Carica in memoria le righe della tabella (ID -> campi utili).
Private Sub LeggiRighe(ByVal db As Object)
    Dim rs As Object
    Set mRighe = CreateObject("Scripting.Dictionary")
    Set rs = db.OpenRecordset("SELECT * FROM [" & TABELLA_MENU & "] ORDER BY ID", 4)
    Do Until rs.EOF
        mRighe.Add CStr(rs!Id), Array(CStr(Nz(rs!Caption, "")), CStr(Nz(rs!TagNuovo, "")), _
            CStr(Nz(rs!tagVoce, "")), CStr(Nz(rs!StatoVoce, "")), CLng(Nz(rs!TipoControlloCodice, 0)), _
            CBool(Nz(rs!RichiedeManifestazione, False)), CBool(Nz(rs!SoloInManutenzione, False)), _
            CLng(Nz(rs!IdPadre, 0)))
        rs.MoveNext
    Loop
    rs.Close
    Scrivi "   Righe lette: " & mRighe.Count
End Sub

' Visita ricorsiva della barra: abbina ogni controllo a una riga e lo
' aggiunge al piano (ordine: padre prima dei figli).
Private Sub EsploraBarra(ByVal controlli As Object, ByVal prefisso As String, _
    ByVal percorsoPopup As String, ByVal percorsoPadre As String, ByVal idGenitore As Long)
    Dim ctl As Object, percorsoCtl As String, idRiga As Long, nuovoPopup As String
    For Each ctl In controlli
        percorsoCtl = IIf(Len(prefisso) = 0, "", prefisso & ".") & ctl.index
        If ctl.Type <> 1 And ctl.Type <> 10 Then
            Bloccante percorsoCtl & " '" & ctl.Caption & "': tipo di controllo " & ctl.Type & " non gestito."
        End If
        idRiga = AbbinaRiga(ctl, idGenitore, percorsoCtl)
        mPiano.Add Array(percorsoCtl, percorsoPadre, idRiga, CLng(ctl.index), percorsoPopup, CStr(ctl.Caption), _
            AzioneControllo(ctl), CStr(ctl.TooltipText), CBool(ctl.BeginGroup), CLng(ctl.Type), _
            CStr(ctl.tag), CBool(ctl.Visible), CBool(ctl.Enabled))
        If ctl.Type = 10 Then
            nuovoPopup = IIf(Len(percorsoPopup) = 0, "", percorsoPopup & "|") & CStr(ctl.Caption)
            ' Il figlio di un controllo senza riga (idRiga = 0) ha padre 0 qui:
            ' l'abbinamento dei figli usa comunque il Tag.
            Call EsploraBarra(ctl.Controls, percorsoCtl, nuovoPopup, percorsoCtl, idRiga)
        End If
    Next ctl
End Sub

' Aggiunge al piano un controllo creato durante l'installazione (Gestione menu).
Private Sub AggiungiAlPiano(ByVal ctl As Object, ByVal contenitore As Object)
    Dim elemento As Variant, percorsoPadre As String, popupPadre As String
    ' Trova nel piano il contenitore (per Tag) per ricavarne percorso e popup.
    For Each elemento In mPiano
        If StrComp(CStr(elemento(P_TAG)), CStr(contenitore.tag), vbTextCompare) = 0 Then
            percorsoPadre = CStr(elemento(P_PERCORSO))
            popupPadre = IIf(Len(CStr(elemento(P_POPUP))) = 0, "", CStr(elemento(P_POPUP)) & "|") & CStr(elemento(P_CAPTION))
            Exit For
        End If
    Next elemento
    If Len(percorsoPadre) = 0 Then Err.Raise vbObjectError + 9703, , "Menu Utility non presente nel piano."
    mPiano.Add Array(percorsoPadre & "." & ctl.index, percorsoPadre, 0&, CLng(ctl.index), popupPadre, _
        CStr(ctl.Caption), CStr(ctl.onAction), CStr(ctl.TooltipText), CBool(ctl.BeginGroup), 1&, _
        CStr(ctl.tag), True, True)
End Sub

' Cerca la riga del controllo. Restituisce l'ID (0 = nessuna riga: ne verra'
' creata una nuova).
Private Function AbbinaRiga(ByVal ctl As Object, ByVal idGenitore As Long, ByVal percorsoCtl As String) As Long
    Dim chiave As Variant, r As Variant, tagCtl As String, attive As Long, dismesse As Long
    Dim idAttiva As Long, idDismessa As Long, didascalia As String
    tagCtl = CStr(ctl.tag)
    didascalia = Normalizza(CStr(ctl.Caption))
    For Each chiave In mRighe.Keys
        If Not mUsate.Exists(CStr(chiave)) Then
            r = mRighe.Item(chiave)
            If Len(tagCtl) > 0 Then
                ' Con Tag: stessa TagNuovo o TagVoce.
                If StrComp(CStr(r(R_TAGNUOVO)), tagCtl, vbTextCompare) = 0 Or _
                   StrComp(CStr(r(R_TAGVOCE)), tagCtl, vbTextCompare) = 0 Then
                    If UCase$(CStr(r(R_STATO))) = "DISMESSA" Then
                        dismesse = dismesse + 1
                        If idDismessa = 0 Then idDismessa = CLng(chiave)
                    Else
                        attive = attive + 1
                        If idAttiva = 0 Then idAttiva = CLng(chiave)
                    End If
                End If
            Else
                ' Senza Tag (menu File, Apri, Esci): stessa didascalia e stesso padre.
                If Len(CStr(r(R_TAGNUOVO))) = 0 And Len(CStr(r(R_TAGVOCE))) = 0 And _
                   UCase$(CStr(r(R_STATO))) <> "DISMESSA" And Normalizza(CStr(r(R_CAPTION))) = didascalia And _
                   (CLng(r(R_PADRE)) = idGenitore Or CLng(r(R_PADRE)) = 0) Then
                    attive = attive + 1
                    If idAttiva = 0 Then idAttiva = CLng(chiave)
                End If
            End If
        End If
    Next chiave

    If attive > 1 Then
        Bloccante percorsoCtl & " '" & ctl.Caption & "': " & attive & " righe possibili (Tag '" & tagCtl & "')."
        Exit Function
    End If
    If attive = 1 Then
        AbbinaRiga = idAttiva
    ElseIf dismesse > 0 Then
        AbbinaRiga = idDismessa
        Avviso percorsoCtl & " '" & ctl.Caption & "': trovata solo la riga DISMESSA ID " & idDismessa & _
            ", torna ATTIVA perche' il controllo esiste."
    Else
        Avviso percorsoCtl & " '" & ctl.Caption & "' (Tag '" & tagCtl & "'): nessuna riga, ne verra' creata una nuova."
        Exit Function
    End If
    mUsate(CStr(AbbinaRiga)) = True
    r = mRighe.Item(CStr(AbbinaRiga))
    If CLng(r(R_TIPO)) <> CLng(ctl.Type) Then
        Avviso percorsoCtl & " ID " & AbbinaRiga & ": tipo in tabella " & r(R_TIPO) & ", nella barra " & ctl.Type & " (vale la barra)."
    End If
    If Normalizza(CStr(r(R_CAPTION))) <> didascalia Then
        Avviso percorsoCtl & " ID " & AbbinaRiga & ": didascalia in tabella '" & r(R_CAPTION) & _
            "', nella barra '" & ctl.Caption & "' (vale la barra)."
    End If
    If Not CBool(ctl.Visible) And Not (CBool(r(R_MANIF)) Or CBool(r(R_MANUT)) Or _
        InStr(1, TAG_SOLO_CON_LOCALITA & TAG_REGOLA_PROGRAMMA, "|" & UCase$(tagCtl) & "|") > 0) Then
        Avviso percorsoCtl & " ID " & AbbinaRiga & " '" & ctl.Caption & "': ora nascosta e senza regole: resta com'e'."
    End If
End Function

' Azione del controllo (solo per i comandi; i menu non ne hanno).
Private Function AzioneControllo(ByVal ctl As Object) As String
    On Error Resume Next
    If ctl.Type = 1 Then AzioneControllo = CStr(ctl.onAction)
End Function

' Didascalia confrontabile (come nel motore).
Private Function Normalizza(ByVal testo As String) As String
    Normalizza = UCase$(Trim$(Replace(Replace(testo, "&", ""), "...", "")))
End Function

' =============================================================================
' EMERGENZA: torna alla situazione precedente all'installazione
' =============================================================================
Public Sub MenuDBMaster_Annulla()
    Dim db As Object, nomeCopia As String, ctl As Object, campi As String, fld As Object
    On Error GoTo errore
    Set db = CurrentDb
    nomeCopia = LeggiProprieta(db, "DBMMenuCopiaPreInstallazione")
    If Len(nomeCopia) = 0 Then Err.Raise vbObjectError + 9710, , "Copia della tabella non registrata: niente da annullare."
    If MsgBox("Rimettere la tabella del menu dalla copia " & nomeCopia & " e togliere la voce 'Gestione menu'?", _
        vbQuestion Or vbYesNo Or vbDefaultButton2, "Annulla installazione menu") <> vbYes Then Exit Sub
    ' Campi della copia (il formato vecchio): solo quelli vengono ricopiati.
    For Each fld In db.TableDefs(nomeCopia).Fields
        campi = campi & IIf(Len(campi) = 0, "", ",") & "[" & fld.Name & "]"
    Next fld
    DBEngine.Workspaces(0).BeginTrans
    db.Execute "DELETE * FROM [" & TABELLA_MENU & "]", 128
    db.Execute "INSERT INTO [" & TABELLA_MENU & "] (" & campi & ") SELECT " & campi & " FROM [" & nomeCopia & "]", 128
    DBEngine.Workspaces(0).CommitTrans
    Set ctl = Application.CommandBars(NOME_BARRA_MENU).FindControl(, , DBM_TAG_EDITOR_MENU, , True)
    If Not ctl Is Nothing Then ctl.Delete
    On Error Resume Next
    db.Properties.Delete "DBMMenuSchemaVersion"
    On Error GoTo errore
    RegistraEvento "MenuDBMaster_Annulla", "Tabella del menu ripristinata da " & nomeCopia
    MsgBox "Tabella del menu ripristinata da " & nomeCopia & "." & vbCrLf & _
        "La gestione strutturale risulta non installata.", vbInformation
    Exit Sub
errore:
    MsgBox "Annullamento interrotto: " & Err.Number & vbCrLf & Err.Description, vbExclamation
End Sub

' =============================================================================
' DOPO IL COLLAUDO: eliminazione della vecchia gestione del menu
' =============================================================================
Public Sub MenuDBMaster_RimuoviVecchiaGestione()
    Dim moduli As Variant, nomeOggetto As Variant, eliminati As String, db As Object, qdf As Object
    On Error GoTo errore
    If Not DBMMenuSchemaStruttura() Then Err.Raise vbObjectError + 9720, , _
        "La nuova gestione non risulta installata: eseguire prima MenuDBMaster_Installa."
    If MsgBox("Eliminare la vecchia gestione del menu?" & vbCrLf & vbCrLf & _
        "Moduli: modApplicaMenuLegacyDaTabella, modGestioneMenuDaTabella, modInserimentoMenuApplicativo," & vbCrLf & _
        "modRiordinoMenuApplicativo, modVisibilitaMenuApplicativo, modVistaMenuApplicativo" & vbCrLf & _
        "Maschera: GestioneMenuApplicativo   Query: qryVistaGerarchicaMenu", _
        vbQuestion Or vbYesNo Or vbDefaultButton2, "Rimozione vecchia gestione menu") <> vbYes Then Exit Sub
    If CurrentProject.AllForms("GestioneMenuApplicativo").IsLoaded Then DoCmd.Close acForm, "GestioneMenuApplicativo", acSaveNo
    If OggettoEsiste(CurrentProject.AllForms, "GestioneMenuApplicativo") Then
        DoCmd.DeleteObject acForm, "GestioneMenuApplicativo"
        eliminati = eliminati & vbCrLf & "maschera GestioneMenuApplicativo"
    End If
    moduli = Array("modApplicaMenuLegacyDaTabella", "modGestioneMenuDaTabella", "modInserimentoMenuApplicativo", _
        "modRiordinoMenuApplicativo", "modVisibilitaMenuApplicativo", "modVistaMenuApplicativo")
    For Each nomeOggetto In moduli
        If OggettoEsiste(CurrentProject.AllModules, CStr(nomeOggetto)) Then
            DoCmd.DeleteObject acModule, CStr(nomeOggetto)
            eliminati = eliminati & vbCrLf & "modulo " & nomeOggetto
        End If
    Next nomeOggetto
    Set db = CurrentDb
    For Each qdf In db.QueryDefs
        If StrComp(qdf.Name, "qryVistaGerarchicaMenu", vbTextCompare) = 0 Then
            db.QueryDefs.Delete "qryVistaGerarchicaMenu"
            eliminati = eliminati & vbCrLf & "query qryVistaGerarchicaMenu"
            Exit For
        End If
    Next qdf
    RegistraEvento "MenuDBMaster_RimuoviVecchiaGestione", "Eliminati:" & Replace(eliminati, vbCrLf, " ")
    MsgBox "Eliminati:" & eliminati & vbCrLf & vbCrLf & _
        "Ora: Debug > Compila, poi Export completo con Version Control.", vbInformation
    Exit Sub
errore:
    MsgBox "Rimozione interrotta: " & Err.Number & vbCrLf & Err.Description, vbExclamation
End Sub

Private Function OggettoEsiste(ByVal raccolta As Object, ByVal nomeOggetto As String) As Boolean
    Dim ogg As Object
    For Each ogg In raccolta
        If StrComp(ogg.Name, nomeOggetto, vbTextCompare) = 0 Then
            OggettoEsiste = True
            Exit Function
        End If
    Next ogg
End Function

' =============================================================================
' VOCI DELLA PUBBLICAZIONE WEB V2 (dopo l'importazione di modPubblicazioneWeb)
' =============================================================================
Public Sub MenuDBMaster_VociPubblicazioneWebV2()
    On Error GoTo errore
    If Not OggettoEsiste(CurrentProject.AllModules, "modPubblicazioneWeb") Then Err.Raise vbObjectError + 9730, , _
        "Importare prima il modulo modPubblicazioneWeb (Merge build)."
    ' Stesse voci e stesso posto (menu Risultati) di DBMeeting.
    ' Le prime tre richiedono una localita' scelta, l'ultima solo manutenzione.
    DBMMenuAggiungiVoceDaCodice NOME_BARRA_MENU, TAG_MENU_RISULTATI, "Attiva Pubblicazione Online", _
        "=AttivaDisattivaPubblicazioneWebV2()", "Attiva o disattiva la pubblicazione online v2", True, True, False, True
    DBMMenuAggiungiVoceDaCodice NOME_BARRA_MENU, TAG_MENU_RISULTATI, "Crea Indice Gare Online", _
        "=CreaIndiceOnline()", "Crea e pubblica l'indice delle gare", False, True, False, True
    DBMMenuAggiungiVoceDaCodice NOME_BARRA_MENU, TAG_MENU_RISULTATI, "Azzera pubblicazione Online", _
        "=AzzeraPubblicazioneWebV2()", "Azzera la pubblicazione di una gara o di tutte", False, True, False, True
    DBMMenuAggiungiVoceDaCodice NOME_BARRA_MENU, TAG_MENU_RISULTATI, "Trasferisci Risorse Online", _
        "=InviaRisorseWebV2()", "Invia al sito pagina, stile e script (solo manutenzione)", False, False, True, True
    ' Crea davvero le voci nella barra.
    Call DBMMenuApplicaStruttura(True)
    Exit Sub
errore:
    MsgBox "Voci pubblicazione web interrotte: " & Err.Number & vbCrLf & Err.Description, vbExclamation
End Sub

' =============================================================================
' LOG E PROPRIETA'
' =============================================================================
Private Sub ApriLog(ByVal Intestazione As String)
    Dim cartella As String
    cartella = CurrentProject.path & "\Log"
    If Len(Dir(cartella, vbDirectory)) = 0 Then MkDir cartella
    mLog = cartella & "\MenuDBMaster_Installazione_" & Format$(Now, "yyyymmdd_hhnnss") & ".txt"
    Scrivi "Installazione gestione menu da tabella - " & Intestazione & " - " & Format$(Now, "dd/mm/yyyy hh:nn:ss")
    Scrivi "Database: " & CurrentProject.FullName
End Sub

Private Sub Scrivi(ByVal testo As String)
    Dim f As Integer
    f = FreeFile
    Open mLog For Append As #f
    Print #f, testo
    Close #f
End Sub

Private Sub Bloccante(ByVal testo As String)
    mBloccanti = mBloccanti + 1
    Scrivi "   BLOCCANTE: " & testo
End Sub

Private Sub Avviso(ByVal testo As String)
    mAvvisi = mAvvisi + 1
    Scrivi "   AVVISO: " & testo
End Sub

Private Function LeggiProprieta(ByVal db As Object, ByVal nomeProp As String) As String
    On Error Resume Next
    LeggiProprieta = CStr(db.Properties(nomeProp).Value)
End Function

' Scrive una proprieta' testo del database, creandola se manca (10 = dbText).
Private Sub ScriviProprieta(ByVal db As Object, ByVal nomeProp As String, ByVal valore As String)
    On Error GoTo crea
    db.Properties(nomeProp).Value = valore
    Exit Sub
crea:
    If Err.Number <> 3270 Then Err.Raise Err.Number, "ScriviProprieta", Err.Description
    db.Properties.Append db.CreateProperty(nomeProp, 10, valore)
End Sub
