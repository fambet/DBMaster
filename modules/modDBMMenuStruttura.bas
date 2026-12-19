Attribute VB_Name = "modDBMMenuStruttura"
Option Compare Database
Option Explicit
' =============================================================================
' modDBMMenuStruttura
'
' SCOPO
'   Modifica della STRUTTURA del menu (barra legacy CommandBar) a partire
'   dalla tabella TabMenuLegacyConfig. Il lavoro e' sempre in due tempi:
'     1) l'editor (maschera DBMGestioneMenu) scrive in tabella cosa si vuole:
'        voci nuove (StatoVoce = 'NUOVA'), modifiche (AzioneManutenzione =
'        'AGGIORNA'), nuovo ordine (OrdineVisualizzazione), rimozioni
'        (StatoVoce = 'DA_ELIMINARE'). La barra non cambia.
'     2) "Applica" (DBMMenuApplicaStruttura True) porta la barra a coincidere
'        con la tabella, poi aggiorna la tabella con le posizioni reali.
'
' STATI DI UNA VOCE (campo StatoVoce)
'   ATTIVA        presente nella barra
'   NUOVA         da creare al prossimo Applica
'   DA_ELIMINARE  da togliere al prossimo Applica
'   ELIMINATA     tolta: la riga resta come storico, non conta piu'
'
' COME FUNZIONA "APPLICA" (DBMMenuApplicaStruttura)
'   - verifica la gerarchia in tabella (padri, cicli, ordini, Tag unici);
'   - censisce la barra: ogni controllo deve corrispondere a UNA riga, e non
'     devono esserci controlli fuori tabella (altrimenti si ferma);
'   - scrive il piano in <cartella del database>\DBMMenu_Piano_*.txt;
'   - con applica = False si ferma qui (solo verifica);
'   - con applica = True fa una copia di recupero di ogni barra coinvolta,
'     crea le voci nuove, riordina, applica le proprieta', toglie le voci da
'     eliminare, e solo alla fine aggiorna la tabella in una transazione.
'     Se qualcosa va storto rimette la barra com'era dalla copia di recupero.
'
' SICUREZZA
'   Le scritture in tabella passano da un workspace DAO privato (apertura
'   separata del database) per usare le transazioni senza interferire con
'   le maschere aperte. Tutte le operazioni richiedono la manutenzione
'   attiva e la struttura installata (proprieta' DBMMenuSchemaVersion = 2).
'   Le voci riservate (menu "Tasto Shift" e "Gestione menu") non si possono
'   modificare, spostare o togliere.
'
' MODULO COMUNE: deve restare identico in DBMaster e DBMeeting.
'
' Solo late binding (DAO e CommandBar As Object). Costanti DAO usate come
' numeri: 2 = dbOpenDynaset, 4 = dbOpenSnapshot, 128 = dbFailOnError,
' 2 nel CreateWorkspace = dbUseJet. Tipi di controllo Office: 1 = comando
' (msoControlButton), 10 = menu a tendina (msoControlPopup).
'
' REGISTRO MODIFICHE
'   27/11/2026  Revisione 3218-R2 (DBMeeting): salvataggio invariato,
'               traccia sintetica.
'   19/12/2026  Portato in DBMaster come modulo comune: commenti; tolta
'               DBMMenuRecupera153 (recupero una tantum del database
'               DBMeeting, gia' eseguito); aggiunta DBMMenuAggiungiVoceDaCodice
'               per le procedure che installano nuove voci di menu.
'               Da riportare identico in DBMeeting dopo la Coppa Brema.
' =============================================================================

Private Const TABELLA As String = "TabMenuLegacyConfig"
' REGOLABILE: True scrive nel log anche una riga per ogni voce elaborata
' (utile solo per diagnosi, rende il log molto lungo).
Private Const TracciaDettagliata As Boolean = False
' True mentre DBMMenuApplicaStruttura sta lavorando (blocca operazioni
' concorrenti e l'aggiornamento dello stato del menu).
Private mApplicazione As Boolean
' Fase e voce correnti: finiscono nel messaggio e nel log in caso di errore.
Private mFaseVerifica As String
Private mVoceVerifica As Long
' Percorso del log dell'operazione in corso ("" = nessun log aperto).
Private mLogOperazione As String
' Contatore per dare nomi unici alle barre di recupero.
Private mNumeroCopia As Long

' -----------------------------------------------------------------------------
' DBMMenuSchemaStruttura
'   True se la gestione strutturale e' installata: proprieta' del database
'   DBMMenuSchemaVersion = "2" (la scrive l'installazione/migrazione).
' -----------------------------------------------------------------------------
Public Function DBMMenuSchemaStruttura() As Boolean
    Dim db As Object
    On Error GoTo errore
    Set db = CurrentDb
    DBMMenuSchemaStruttura = (CStr(db.Properties("DBMMenuSchemaVersion").Value) = "2")
    Exit Function
errore:
    If Err.Number <> 3270 Then Err.Raise Err.Number, "DBMMenuSchemaStruttura", Err.Description
End Function

' -----------------------------------------------------------------------------
' DBMMenuFiltroPresenti
'   Condizione SQL delle righe che hanno (o devono ancora avere) un
'   controllo nella barra: attive, e da eliminare ma ancora presenti.
' -----------------------------------------------------------------------------
Public Function DBMMenuFiltroPresenti() As String
    If DBMMenuSchemaStruttura() Then
        DBMMenuFiltroPresenti = "(StatoVoce='ATTIVA' OR (StatoVoce='DA_ELIMINARE' AND PercorsoIndici Is Not Null AND PercorsoIndici<>''))"
    Else
        DBMMenuFiltroPresenti = "1=1"
    End If
End Function

' Requisiti di ogni modifica: struttura installata, manutenzione attiva,
' nessuna applicazione in corso.
Private Sub RichiediGestione()
    If Not DBMMenuSchemaStruttura() Then Err.Raise 5, , "Installare l'estensione strutturale del menu."
    If Not DBMMenuManutenzioneAttiva() Then Err.Raise 5, , "Manutenzione non attiva."
    If mApplicazione Then Err.Raise 5, , "Applicazione del menu gia in corso."
End Sub


' True mentre e' in corso DBMMenuApplicaStruttura.
Public Function DBMMenuOperazioneInCorso() As Boolean
    DBMMenuOperazioneInCorso = mApplicazione
End Function

' Apre il database in un workspace privato (2 = dbUseJet) per poter usare
' BeginTrans/CommitTrans sulla tabella del menu.
Private Sub ApriArchivioMenu(ByRef ws As Object, ByRef db As Object)
    Set ws = DBEngine.CreateWorkspace("DBMMenuPrivato", "admin", "", 2)
    Set db = ws.OpenDatabase(CurrentProject.FullName, False, False)
End Sub

Private Sub ChiudiArchivioMenu(ByRef ws As Object, ByRef db As Object)
    If Not db Is Nothing Then db.Close
    Set db = Nothing
    If Not ws Is Nothing Then ws.Close
    Set ws = Nothing
End Sub

' Prima posizione libera in fondo ai fratelli (stessa barra e stesso padre).
Private Function OrdineSuccessivo(ByVal db As Object, ByVal barra As String, ByVal padre As Long) As Long
    Dim cursore As Object
    Set cursore = db.OpenRecordset("SELECT Max(OrdineVisualizzazione) AS Ultimo FROM " & TABELLA & _
        " WHERE " & FratelliSQL(barra, padre, True), 4)
    OrdineSuccessivo = CLng(Nz(cursore!ultimo, 0)) + 1
    cursore.Close
End Function

' Svuota temporaneamente gli elenchi dell'editor aperto (che leggono la
' tabella) per non tenere letture aperte durante le scritture; li
' rimette RipristinaElenchi.
Private Sub SospendiElenchi(ByRef origini As Collection)
    Dim frm As Object, ctl As Object
    Set origini = New Collection
    If Not CurrentProject.AllForms(DBM_NOME_EDITOR_MENU).IsLoaded Then Exit Sub
    Set frm = Forms(DBM_NOME_EDITOR_MENU)
    If frm.CurrentView = 0 Then Exit Sub
    For Each ctl In frm.Controls
        If ctl.ControlType = acComboBox Or ctl.ControlType = acListBox Then
            origini.Add Array(CStr(ctl.Name), CStr(ctl.RowSource), ctl.Value)
        End If
    Next ctl
    For Each ctl In frm.Controls
        If ctl.ControlType = acComboBox Or ctl.ControlType = acListBox Then
            ctl.RowSource = ""
            ctl.Requery
        End If
    Next ctl
End Sub

Private Sub RipristinaElenchi(ByVal origini As Collection)
    Dim frm As Object, dati As Variant, ctl As Object
    If origini Is Nothing Then Exit Sub
    If Not CurrentProject.AllForms(DBM_NOME_EDITOR_MENU).IsLoaded Then Exit Sub
    Set frm = Forms(DBM_NOME_EDITOR_MENU)
    For Each dati In origini
        Set ctl = frm.Controls(CStr(dati(0)))
        ctl.RowSource = CStr(dati(1))
        ctl.Requery
        On Error Resume Next
        ctl.Value = dati(2)
        On Error GoTo 0
    Next dati
End Sub

' Scripting.Dictionary che non distingue maiuscole/minuscole.
Private Function Dizionario() As Object
    Dim risultato As Object
    Set risultato = CreateObject("Scripting.Dictionary")
    risultato.CompareMode = vbTextCompare
    Set Dizionario = risultato
End Function

Private Sub RegistraOggetto(ByVal mappa As Object, ByVal chiave As String, ByVal valore As Object)
    If valore Is Nothing Then Err.Raise 424, "RegistraOggetto", "Riferimento oggetto assente: " & chiave
    mappa.Add chiave, Empty
    Set mappa.Item(chiave) = valore
End Sub

' Annota la fase corrente (per il messaggio di errore) e la scrive nel log.
Private Sub FaseVerifica(ByVal Descrizione As String, Optional ByVal idVoce As Long = 0)
    mFaseVerifica = Descrizione
    mVoceVerifica = idVoce
    ' Il contesto resta aggiornato per l'errore, anche senza scrivere ogni riga.
    If idVoce > 0 And Not TracciaDettagliata Then Exit Sub
    If Len(mLogOperazione) > 0 Then
        ScriviTraccia mLogOperazione, "FASE | " & Descrizione & IIf(idVoce > 0, " | ID=" & idVoce, "")
    End If
End Sub

Private Sub ScriviTraccia(ByVal Percorso As String, ByVal Messaggio As String)
    Dim fs As Object, file As Object
    On Error Resume Next
    If Len(Percorso) = 0 Then Exit Sub
    Set fs = CreateObject("Scripting.FileSystemObject")
    Set file = fs.OpenTextFile(Percorso, 8, True, -1)
    file.WriteLine Format$(Now, "hh:nn:ss") & " | " & Messaggio
    file.Close
End Sub

' Apre la riga della voce idVoce (4 = sola lettura, 2 = modificabile).
Private Function riga(ByVal db As Object, ByVal idVoce As Long, Optional ByVal Tipo As Long = 4) As Object
    Dim risultato As Object
    Set risultato = db.OpenRecordset("SELECT * FROM " & TABELLA & " WHERE ID=" & idVoce, Tipo)
    If risultato.EOF Then
        risultato.Close
        Err.Raise 5, , "Voce non trovata: " & idVoce
    End If
    Set riga = risultato
End Function

' -----------------------------------------------------------------------------
' DBMMenuVoceProtetta
'   Voci riservate: menu "Tasto Shift" (protezione) e "Gestione menu"
'   (editor). Non si possono modificare, spostare ne' togliere.
' -----------------------------------------------------------------------------
Public Function DBMMenuVoceProtetta(ByVal rs As Object) As Boolean
    Dim Percorso As String, tag As String
    Percorso = Replace(CStr(Nz(rs!percorsoPopup, "")) & "|" & CStr(Nz(rs!Caption, "")), "&", "")
    tag = CStr(Nz(rs!TagOriginale, ""))
    DBMMenuVoceProtetta = InStr(1, Percorso, "Tasto Shift", vbTextCompare) > 0 Or _
        StrComp(tag, "TastoShift", vbTextCompare) = 0 Or _
        StrComp(tag, DBM_TAG_EDITOR_MENU, vbTextCompare) = 0
End Function

Private Function stato(ByVal rs As Object) As String
    stato = UCase$(CStr(Nz(rs!StatoVoce, "ATTIVA")))
End Function

' Identificativo della voce nella barra: TagNuovo, TagVoce, TagOriginale,
' altrimenti "DBM_Voce_<ID>" (assegnato al primo Applica).
Private Function TagEffettivo(ByVal rs As Object) As String
    TagEffettivo = CStr(Nz(rs!TagNuovo, ""))
    If Len(TagEffettivo) = 0 Then TagEffettivo = CStr(Nz(rs!tagVoce, ""))
    If Len(TagEffettivo) = 0 Then TagEffettivo = CStr(Nz(rs!TagOriginale, ""))
    If Len(TagEffettivo) = 0 Then TagEffettivo = "DBM_Voce_" & rs!Id
End Function

Private Function TestoSql(ByVal valore As String) As String
    TestoSql = "'" & Replace(valore, "'", "''") & "'"
End Function

' Condizione SQL delle voci sorelle (stessa barra e stesso padre).
Private Function FratelliSQL(ByVal barra As String, ByVal padre As Long, Optional ByVal includeRimozioni As Boolean = False) As String
    FratelliSQL = "NomeBarra=" & TestoSql(barra) & " AND " & IIf(padre = 0, "IDPadre Is Null", "IDPadre=" & padre) & " AND StatoVoce<>'ELIMINATA'"
    If Not includeRimozioni Then FratelliSQL = FratelliSQL & " AND StatoVoce<>'DA_ELIMINARE'"
End Function

' -----------------------------------------------------------------------------
' DBMMenuFirmaRiga
'   "Impronta" dei campi modificabili di una riga: l'editor la legge
'   all'apertura della voce e la riconfronta al salvataggio, per non
'   sovrascrivere modifiche fatte nel frattempo da altri.
' -----------------------------------------------------------------------------
Public Function DBMMenuFirmaRiga(ByVal rs As Object) As String
    Dim campo As Variant, valore As String, risultato As String
    For Each campo In Split("CaptionNuova|OnAction|TooltipText|BeginGroup|RichiedeManifestazione|SoloInManutenzione|NascondiSeNonAbilitata|VisibileBase|AbilitatoBase|DaGestire|AzioneManutenzione|IDPadre|OrdineVisualizzazione|StatoVoce", "|")
        valore = CStr(Nz(rs.Fields(CStr(campo)).Value, ""))
        risultato = risultato & Len(valore) & ":" & valore
    Next campo
    DBMMenuFirmaRiga = risultato
End Function

' Percorso leggibile della voce, es. "Risultati > Gare" (per gli elenchi).
Public Function DBMMenuPercorsoVoce(ByVal idVoce As Long) As String
    Dim db As Object, rs As Object, corrente As Long, visitati As Object
    Dim Titolo As String, risultato As String
    On Error GoTo errore
    Set db = CurrentDb
    Set visitati = Dizionario()
    corrente = idVoce
    Do While corrente > 0
        If visitati.Exists(CStr(corrente)) Then Err.Raise 5, , "Ciclo nella gerarchia."
        visitati.Add CStr(corrente), True
        If visitati.Count > 32 Then Err.Raise 5, , "Gerarchia troppo profonda."
        Set rs = riga(db, corrente)
        Titolo = Replace(CStr(Nz(rs!captionNuova, rs!Caption)), "&", "")
        If Len(risultato) = 0 Then
            risultato = Titolo
        Else
            risultato = Titolo & " > " & risultato
        End If
        corrente = CLng(Nz(rs!IdPadre, 0))
        rs.Close
    Loop
    DBMMenuPercorsoVoce = risultato
    Exit Function
errore:
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close
    DBMMenuPercorsoVoce = "[Gerarchia non valida: " & idVoce & "]"
End Function

' Chiave di ordinamento gerarchico (ordine_ID.ordine_ID...) per gli elenchi.
Public Function DBMMenuChiaveVoce(ByVal idVoce As Long) As String
    Dim db As Object, rs As Object, corrente As Long, visitati As Object
    Dim segmento As String, risultato As String
    On Error GoTo errore
    Set db = CurrentDb
    Set visitati = Dizionario()
    corrente = idVoce
    Do While corrente > 0
        If visitati.Exists(CStr(corrente)) Then Err.Raise 5, , "Ciclo nella gerarchia."
        visitati.Add CStr(corrente), True
        If visitati.Count > 32 Then Err.Raise 5, , "Gerarchia troppo profonda."
        Set rs = riga(db, corrente)
        segmento = Format$(CLng(Nz(rs!OrdineVisualizzazione, 0)), "000000") & "_" & Format$(corrente, "000000")
        If Len(risultato) = 0 Then
            risultato = segmento
        Else
            risultato = segmento & "." & risultato
        End If
        corrente = CLng(Nz(rs!IdPadre, 0))
        rs.Close
    Loop
    DBMMenuChiaveVoce = risultato
    Exit Function
errore:
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close
    DBMMenuChiaveVoce = "ZZZ_" & idVoce
End Function

' -----------------------------------------------------------------------------
' DBMMenuSalvaPannello  (pulsante "Salva" dell'editor)
'   Scrive in tabella la voce nuova o modificata nel pannello dell'editor.
'   La barra NON cambia: serve poi "Applica". Restituisce l'ID della voce.
' -----------------------------------------------------------------------------
Public Function DBMMenuSalvaPannello(ByVal frm As Object, ByVal idVoce As Long, ByVal nuova As Boolean, _
    ByVal barra As String, ByVal Tipo As Long, ByVal firmaPrecedente As String) As Long
    Dim db As Object, ws As Object, rs As Object, rsPadre As Object, padre As Long, Titolo As String, azione As String
    Dim suggerimento As String, transazione As Boolean, Numero As Long, Descrizione As String
    Dim origini As Collection
    On Error GoTo errore
    RichiediGestione
    Titolo = Trim$(CStr(Nz(frm!txtDescrizione, "")))
    azione = Trim$(CStr(Nz(frm!txtAzione, "")))
    suggerimento = CStr(Nz(frm!txtTooltip, ""))
    padre = CLng(Nz(frm!cboPadre, 0))
    If Len(Titolo) = 0 Or Len(Titolo) > 255 Then Err.Raise 5, , "Descrizione: da 1 a 255 caratteri."
    If Len(suggerimento) > 255 Then Err.Raise 5, , "Suggerimento: massimo 255 caratteri."
    If Tipo <> 1 And Tipo <> 10 Then Err.Raise 5, , "Tipo voce non supportato."
    If Tipo = 10 And Len(azione) > 0 Then Err.Raise 5, , "Un menu non deve contenere un'azione."
    If nuova And Tipo = 1 And Len(azione) = 0 Then Err.Raise 5, , "Specificare l'azione del nuovo comando."
    If Len(barra) = 0 Then Err.Raise 5, , "Selezionare una barra."
    SospendiElenchi origini
    ApriArchivioMenu ws, db
    If padre > 0 Then
        Set rsPadre = riga(db, padre)
        If CLng(rsPadre!TipoControlloCodice) <> 10 Then Err.Raise 5, , "Il padre deve essere un menu."
        If DBMMenuVoceProtetta(rsPadre) Then Err.Raise 5, , "Non si possono aggiungere o spostare voci in un menu riservato."
        If stato(rsPadre) <> "ATTIVA" And stato(rsPadre) <> "NUOVA" Then Err.Raise 5, , "Il menu padre non e disponibile."
        If StrComp(CStr(rsPadre!nomeBarra), barra, vbTextCompare) <> 0 Then Err.Raise 5, , "Il padre appartiene a un'altra barra."
        rsPadre.Close
    End If
    ws.BeginTrans
    transazione = True
    If nuova Then
        Set rs = db.OpenRecordset(TABELLA, 2)
        rs.AddNew
        rs!nomeBarra = barra
        rs!TipoControlloCodice = Tipo
        rs!Caption = Titolo
        rs!StatoVoce = "NUOVA"
        rs!VisibileRilevato = True
        rs!AbilitatoRilevato = True
    Else
        Set rs = riga(db, idVoce, 2)
        If DBMMenuVoceProtetta(rs) Then Err.Raise 5, , "Voce riservata alla protezione."
        If stato(rs) <> "ATTIVA" And stato(rs) <> "NUOVA" Then Err.Raise 5, , "Voce in rimozione o gia eliminata."
        If DBMMenuFirmaRiga(rs) <> firmaPrecedente Then Err.Raise 5, , "Configurazione cambiata: annullare e ricaricare la voce."
        If CLng(rs!TipoControlloCodice) <> Tipo Then Err.Raise 5, , "Il tipo di una voce esistente non puo essere cambiato."
        rs.Edit
    End If
    If nuova Or CLng(Nz(rs!IdPadre, 0)) <> padre Then
        rs!OrdineVisualizzazione = OrdineSuccessivo(db, barra, padre)
    End If
    If padre = 0 Then
        rs!IdPadre = Null
    Else
        rs!IdPadre = padre
    End If
    rs!captionNuova = Titolo
    rs!onAction = azione
    rs!TooltipText = suggerimento
    rs!BeginGroup = CBool(Nz(frm!chkGruppo, False))
    rs!RichiedeManifestazione = CBool(Nz(frm!chkLocalita, False))
    rs!SoloInManutenzione = CBool(Nz(frm!chkManutenzione, False))
    rs!NascondiSeNonAbilitata = CBool(Nz(frm!chkNascondi, False))
    rs!VisibileBase = CBool(Nz(frm!chkVisibile, True))
    rs!AbilitatoBase = CBool(Nz(frm!chkAbilitata, True))
    rs!DaGestire = True
    rs!AzioneManutenzione = "AGGIORNA"
    rs.Update
    If nuova Then
        rs.Bookmark = rs.LastModified
        idVoce = CLng(rs!Id)
        rs.Edit
        rs!TagNuovo = "DBM_Voce_" & idVoce
        rs!tagVoce = rs!TagNuovo
        rs.Update
    End If
    rs.Close
    ValidaGerarchia db
    ws.CommitTrans
    transazione = False
    DBMMenuSalvaPannello = idVoce
    ChiudiArchivioMenu ws, db
    RipristinaElenchi origini
    Exit Function
errore:
    Numero = Err.Number
    Descrizione = Err.Description
    On Error Resume Next
    If transazione Then ws.Rollback
    If Not rs Is Nothing Then rs.Close
    ChiudiArchivioMenu ws, db
    RipristinaElenchi origini
    On Error GoTo 0
    Err.Raise Numero, "DBMMenuSalvaPannello", Descrizione
End Function

' -----------------------------------------------------------------------------
' DBMMenuSpostaVoce  (pulsanti "Sposta su/giu" dell'editor)
'   Scambia l'ordine con la voce sorella precedente (-1) o successiva (1).
'   Restituisce False se la voce e' gia' in cima/in fondo. Barra invariata.
' -----------------------------------------------------------------------------
Public Function DBMMenuSpostaVoce( _
    ByVal idVoce As Long, _
    ByVal direzione As Long) As Boolean

    Dim db As Object
    Dim ws As Object
    Dim rs As Object
    Dim vicino As Object

    Dim padre As Long
    Dim Ordine As Long
    Dim idVicino As Long
    Dim ordineVicino As Long

    Dim barra As String
    Dim confronto As String
    Dim Ordinamento As String
    Dim transazione As Boolean
    Dim Numero As Long
    Dim Descrizione As String

    Dim origini As Collection
    On Error GoTo errore

    RichiediGestione

    If direzione <> -1 And direzione <> 1 Then
        Err.Raise 5, , "Direzione non valida."
    End If

    SospendiElenchi origini
    ApriArchivioMenu ws, db
    Set rs = riga(db, idVoce)

    If DBMMenuVoceProtetta(rs) Then
        Err.Raise 5, , "Voce riservata alla protezione."
    End If

    If stato(rs) <> "ATTIVA" And stato(rs) <> "NUOVA" Then
        Err.Raise 5, , "Voce non spostabile."
    End If

    padre = CLng(Nz(rs!IdPadre, 0))
    Ordine = CLng(rs!OrdineVisualizzazione)
    barra = CStr(rs!nomeBarra)

    rs.Close
    Set rs = Nothing

    confronto = IIf(direzione = -1, "<", ">")
    Ordinamento = IIf(direzione = -1, " DESC", " ASC")

    Set vicino = db.OpenRecordset( _
        "SELECT TOP 1 * FROM TabMenuLegacyConfig " & _
        "WHERE " & FratelliSQL(barra, padre) & _
        " AND OrdineVisualizzazione " & confronto & Ordine & _
        " ORDER BY OrdineVisualizzazione" & Ordinamento & ", ID", 4)

    If vicino.EOF Then
        vicino.Close
        Set vicino = Nothing
        ChiudiArchivioMenu ws, db
        RipristinaElenchi origini
        Exit Function
    End If

    idVicino = CLng(vicino!Id)
    ordineVicino = CLng(vicino!OrdineVisualizzazione)

    vicino.Close
    Set vicino = Nothing

    ws.BeginTrans
    transazione = True

    db.Execute _
        "UPDATE TabMenuLegacyConfig " & _
        "SET OrdineVisualizzazione=" & ordineVicino & _
        " WHERE ID=" & idVoce, 128

    db.Execute _
        "UPDATE TabMenuLegacyConfig " & _
        "SET OrdineVisualizzazione=" & Ordine & _
        " WHERE ID=" & idVicino, 128

    ws.CommitTrans
    transazione = False

    DBMMenuSpostaVoce = True
    ChiudiArchivioMenu ws, db
    RipristinaElenchi origini
    Exit Function
errore:
    Numero = Err.Number
    Descrizione = Err.Description

    On Error Resume Next
    If transazione Then ws.Rollback


    If Not rs Is Nothing Then rs.Close
    If Not vicino Is Nothing Then vicino.Close

    ChiudiArchivioMenu ws, db
    RipristinaElenchi origini
    On Error GoTo 0
    Err.Raise Numero, "DBMMenuSpostaVoce", Descrizione
End Function
' Raccoglie la voce e tutte le sue discendenti (per rimozioni e ripristini).
Private Sub RaccogliRamo(ByVal db As Object, ByVal idVoce As Long, ByVal raccolti As Object)
    Dim rs As Object, figli As Object, chiave As String
    chiave = CStr(idVoce)
    If raccolti.Exists(chiave) Then Err.Raise 5, , "Ciclo nel ramo selezionato."
    Set rs = riga(db, idVoce)
    If DBMMenuVoceProtetta(rs) Then Err.Raise 5, , "Il ramo contiene una voce riservata alla protezione o alla gestione menu."
    raccolti.Add chiave, stato(rs)
    rs.Close
    Set figli = db.OpenRecordset("SELECT ID FROM " & TABELLA & " WHERE IDPadre=" & idVoce & " AND StatoVoce<>'ELIMINATA'", 4)
    Do Until figli.EOF
        RaccogliRamo db, CLng(figli!Id), raccolti
        figli.MoveNext
    Loop
    figli.Close
End Sub

' -----------------------------------------------------------------------------
' DBMMenuSegnaRimozione  (pulsante "Elimina" dell'editor)
'   Chiede conferma e segna DA_ELIMINARE la voce con tutto il suo ramo.
'   La voce sparisce dalla barra solo con "Applica".
' -----------------------------------------------------------------------------
Public Sub DBMMenuSegnaRimozione(ByVal idVoce As Long)
    Dim db As Object, ws As Object, ramo As Object, chiave As Variant, transazione As Boolean
    Dim Numero As Long, Descrizione As String, rs As Object, elenco As String
    Dim origini As Collection
    On Error GoTo errore
    RichiediGestione
    SospendiElenchi origini
    ApriArchivioMenu ws, db
    Set ramo = Dizionario()
    RaccogliRamo db, idVoce, ramo
    For Each chiave In ramo.Keys
        Set rs = riga(db, CLng(chiave))
        If Len(elenco) < 650 Then elenco = elenco & vbCrLf & "- " & DBMMenuPercorsoVoce(CLng(chiave))
        rs.Close
    Next chiave
    If MsgBox("Preparare la rimozione di " & ramo.Count & " voci?" & elenco & vbCrLf & vbCrLf & _
        "La rimozione dal menu avviene solo premendo Applica.", vbQuestion Or vbYesNo Or vbDefaultButton2, "Rimozione menu") <> vbYes Then
        ChiudiArchivioMenu ws, db
        RipristinaElenchi origini
        Exit Sub
    End If
    ws.BeginTrans
    transazione = True
    For Each chiave In ramo.Keys
        db.Execute "UPDATE " & TABELLA & " SET StatoVoce='DA_ELIMINARE' WHERE ID=" & CLng(chiave), 128
    Next chiave
    ws.CommitTrans
    transazione = False
    ChiudiArchivioMenu ws, db
    RipristinaElenchi origini
    Exit Sub
errore:
    Numero = Err.Number
    Descrizione = Err.Description
    On Error Resume Next
    If transazione Then ws.Rollback
    If Not rs Is Nothing Then rs.Close
    ChiudiArchivioMenu ws, db
    RipristinaElenchi origini
    On Error GoTo 0
    Err.Raise Numero, "DBMMenuSegnaRimozione", Descrizione
End Sub

' Annulla una rimozione non ancora applicata (voce e ramo tornano attivi).
Public Sub DBMMenuAnnullaRimozione(ByVal idVoce As Long)
    Dim db As Object, ws As Object, ramo As Object, chiave As Variant, rs As Object
    Dim padre As Long, transazione As Boolean, Numero As Long, Descrizione As String
    Dim origini As Collection
    On Error GoTo errore
    RichiediGestione
    SospendiElenchi origini
    ApriArchivioMenu ws, db
    Set rs = riga(db, idVoce)
    If stato(rs) <> "DA_ELIMINARE" Then Err.Raise 5, , "La voce non ha una rimozione pendente."
    padre = CLng(Nz(rs!IdPadre, 0))
    rs.Close
    If padre > 0 Then
        Set rs = riga(db, padre)
        If stato(rs) = "DA_ELIMINARE" Then Err.Raise 5, , "Annullare prima la rimozione del menu padre."
        rs.Close
    End If
    Set ramo = Dizionario()
    RaccogliRamo db, idVoce, ramo
    ws.BeginTrans
    transazione = True
    For Each chiave In ramo.Keys
        Set rs = riga(db, CLng(chiave), 2)
        If stato(rs) = "DA_ELIMINARE" Then
            rs.Edit
            rs!StatoVoce = IIf(Len(CStr(Nz(rs!PercorsoIndici, ""))) = 0, "NUOVA", "ATTIVA")
            rs.Update
        End If
        rs.Close
    Next chiave
    ws.CommitTrans
    transazione = False
    ChiudiArchivioMenu ws, db
    RipristinaElenchi origini
    Exit Sub
errore:
    Numero = Err.Number
    Descrizione = Err.Description
    On Error Resume Next
    If transazione Then ws.Rollback
    If Not rs Is Nothing Then rs.Close
    ChiudiArchivioMenu ws, db
    RipristinaElenchi origini
    On Error GoTo 0
    Err.Raise Numero, "DBMMenuAnnullaRimozione", Descrizione
End Sub

' Controlli di coerenza sulla tabella: stati validi, ordini >= 1 e non
' duplicati tra fratelli, Tag unici per barra, padri esistenti e di tipo
' menu nella stessa barra, nessun ciclo, profondita' massima 32.
Private Sub ValidaGerarchia(ByVal db As Object)
    Dim rs As Object, nodo As Object, presenti As Object, ordini As Object, tags As Object
    Dim chiave As Variant, valore As Variant, datiPadre As Variant, datiCorrenti As Variant
    Dim visitati As Object, padre As Long, corrente As String
    Dim k As String, tag As String, t As String
    FaseVerifica "Gerarchia: inizializzazione"
    Set presenti = Dizionario()
    Set ordini = Dizionario()
    Set tags = Dizionario()
    Set rs = db.OpenRecordset("SELECT * FROM " & TABELLA & " WHERE StatoVoce<>'ELIMINATA' ORDER BY ID", 4)
    Do Until rs.EOF
        FaseVerifica "Gerarchia: lettura voce", CLng(rs!Id)
        t = stato(rs)
        If t <> "ATTIVA" And t <> "NUOVA" And t <> "DA_ELIMINARE" Then Err.Raise 5, , "Stato non valido, ID " & rs!Id
        padre = CLng(Nz(rs!IdPadre, 0))
        presenti.Add CStr(rs!Id), Array(padre, CStr(rs!nomeBarra), CLng(rs!TipoControlloCodice), t)
        If CLng(Nz(rs!OrdineVisualizzazione, 0)) < 1 Then Err.Raise 5, , "Ordine non valido, ID " & rs!Id
        If t <> "DA_ELIMINARE" Then
            k = CStr(rs!nomeBarra) & "|" & padre & "|" & CLng(rs!OrdineVisualizzazione)
            If ordini.Exists(k) Then Err.Raise 5, , "Ordine duplicato tra fratelli, ID " & rs!Id
            ordini.Add k, True
        End If
        tag = TagEffettivo(rs)
        k = CStr(rs!nomeBarra) & "|" & tag
        If tags.Exists(k) Then Err.Raise 5, , "Identificativo duplicato, ID " & rs!Id
        tags.Add k, True
        If t = "NUOVA" Then
            If CLng(rs!TipoControlloCodice) <> 1 And CLng(rs!TipoControlloCodice) <> 10 Then Err.Raise 5, , "Nuovo controllo non supportato."
            If CLng(rs!TipoControlloCodice) = 1 And Len(Trim$(CStr(Nz(rs!onAction, "")))) = 0 Then Err.Raise 5, , "Azione mancante, ID " & rs!Id
        End If
        If DBMMenuVoceProtetta(rs) And t <> "ATTIVA" Then Err.Raise 5, , "Una voce riservata non puo essere eliminata."
        rs.MoveNext
    Loop
    rs.Close
    For Each chiave In presenti.Keys
        FaseVerifica "Gerarchia: controllo padre", CLng(chiave)
        valore = presenti.Item(CStr(chiave))
        padre = CLng(valore(0))
        If padre > 0 Then
            If Not presenti.Exists(CStr(padre)) Then Err.Raise 5, , "Padre assente, ID " & chiave
            k = CStr(padre)
            datiPadre = presenti.Item(k)
            If CLng(datiPadre(2)) <> 10 Then Err.Raise 5, , "Il padre non e un menu, ID " & chiave
            If StrComp(CStr(datiPadre(1)), CStr(valore(1)), vbTextCompare) <> 0 Then Err.Raise 5, , "Spostamento tra barre non consentito, ID " & chiave
            If CStr(datiPadre(3)) = "DA_ELIMINARE" And CStr(valore(3)) <> "DA_ELIMINARE" Then Err.Raise 5, , "Un menu in rimozione contiene voci attive, ID " & chiave
        End If
        FaseVerifica "Gerarchia: controllo antenati", CLng(chiave)
        Set visitati = Dizionario()
        corrente = CStr(chiave)
        Do While corrente <> "0"
            If visitati.Exists(corrente) Then Err.Raise 5, , "Ciclo nella gerarchia, ID " & chiave
            visitati.Add corrente, True
            If visitati.Count > 32 Then Err.Raise 5, , "Profondita oltre 32 livelli."
            datiCorrenti = presenti.Item(corrente)
            corrente = CStr(datiCorrenti(0))
        Loop
    Next chiave
End Sub

' Numero totale di controlli della barra, sottomenu compresi.
Private Function ContaControlli(ByVal controlli As Object) As Long
    Dim ctl As Object, n As Long
    For Each ctl In controlli
        n = n + 1
        If ctl.Type = 10 Then n = n + ContaControlli(ctl.Controls)
    Next ctl
    ContaControlli = n
End Function

' True se una voce DA_ELIMINARE e' gia' sparita dalla barra (rimozione
' interrotta a meta' in un tentativo precedente).
Private Function RimozioneGiaAssente(ByVal rs As Object, ByVal barra As Object) As Boolean
    Dim tagStabile As String
    If stato(rs) <> "DA_ELIMINARE" Then Exit Function
    tagStabile = CStr(Nz(rs!TagNuovo, ""))
    If Len(tagStabile) = 0 Then tagStabile = CStr(Nz(rs!tagVoce, ""))
    If Len(tagStabile) = 0 Then tagStabile = CStr(Nz(rs!TagOriginale, ""))
    If Len(tagStabile) = 0 Then Exit Function
    RimozioneGiaAssente = (ContaTagVoce(barra.Controls, tagStabile) = 0)
End Function

' Censimento: ogni riga presente deve risolvere un controllo diverso, e il
' numero di controlli di ogni barra deve coincidere con le righe (nessun
' controllo fuori tabella). Barre di sistema escluse.
Private Sub RisolviInventario(ByVal db As Object, ByVal oggetti As Object, ByVal barre As Object, ByVal assenti As Object)
    Dim rs As Object, ctl As Object, altro As Object, barra As Object, esito As String, conta As Object
    Dim idAltro As Variant, Nome As String, k As Variant, identificativi As Object
    Dim chiaveTag As String, valoreTag As String
    FaseVerifica "Inventario: inizializzazione"
    Set conta = Dizionario()
    Set identificativi = Dizionario()
    Set rs = db.OpenRecordset("SELECT * FROM " & TABELLA & " WHERE " & DBMMenuFiltroPresenti() & " ORDER BY ID", 4)
    Do Until rs.EOF
        FaseVerifica "Inventario: risoluzione controllo", CLng(rs!Id)
        Nome = CStr(rs!nomeBarra)
        If Not barre.Exists(Nome) Then
            Set barra = Application.CommandBars(Nome)
            RegistraOggetto barre, Nome, barra
            conta.Add Nome, 0&
        End If
        Set barra = barre.Item(Nome)
        Set ctl = DBMMenuRisolvi(rs, esito)
        If ctl Is Nothing Then
            If RimozioneGiaAssente(rs, barra) Then
                assenti.Add CStr(rs!Id), True
            Else
                Err.Raise 5, , "ID " & rs!Id & " [" & stato(rs) & "]: " & esito
            End If
        Else
            FaseVerifica "Inventario: confronto oggetti", CLng(rs!Id)
            For Each idAltro In oggetti.Keys
                Set altro = oggetti.Item(CStr(idAltro))
                If altro Is ctl Then Err.Raise 5, , "Due configurazioni indicano lo stesso controllo."
            Next idAltro
            RegistraOggetto oggetti, CStr(rs!Id), ctl
            valoreTag = CStr(ctl.tag)
            If Len(valoreTag) = 0 Then valoreTag = TagEffettivo(rs)
            chiaveTag = Nome & "|" & valoreTag
            If identificativi.Exists(chiaveTag) Then Err.Raise 5, , "Identificativo fisico duplicato, ID " & rs!Id
            identificativi.Add chiaveTag, True
            conta(Nome) = CLng(conta(Nome)) + 1
        End If
        rs.MoveNext
    Loop
    rs.Close
    Set rs = db.OpenRecordset("SELECT * FROM " & TABELLA & " WHERE StatoVoce='NUOVA'", 4)
    Do Until rs.EOF
        chiaveTag = CStr(rs!nomeBarra) & "|" & TagEffettivo(rs)
        If identificativi.Exists(chiaveTag) Then Err.Raise 5, , "Il nuovo identificativo e gia in uso, ID " & rs!Id
        identificativi.Add chiaveTag, True
        Nome = CStr(rs!nomeBarra)
        If Not barre.Exists(Nome) Then
            Set barra = Application.CommandBars(Nome)
            RegistraOggetto barre, Nome, barra
            conta.Add Nome, 0&
        End If
        rs.MoveNext
    Loop
    rs.Close
    For Each k In barre.Keys
        FaseVerifica "Inventario: conteggio barra " & CStr(k)
        Set barra = barre.Item(CStr(k))
        If barra.BuiltIn Then Err.Raise 5, , "La barra e di sistema: " & CStr(k)
        If ContaControlli(barra.Controls) <> CLng(conta(CStr(k))) Then
            Err.Raise 5, , "Inventario incompleto o controlli esterni alla configurazione nella barra " & CStr(k)
        End If
    Next k
End Sub

' Confronta due alberi di controlli (originale e copia di recupero).
Private Sub ConfrontaCopie(ByVal originali As Object, ByVal copie As Object)
    Dim i As Long, a As Object, b As Object
    If originali.Count <> copie.Count Then Err.Raise 5, , "Copia di recupero incompleta."
    For i = 1 To originali.Count
        Set a = originali(i)
        Set b = copie(i)
        If a.Type <> b.Type Or a.Id <> b.Id Or CStr(a.Caption) <> CStr(b.Caption) Or CStr(a.tag) <> CStr(b.tag) Then
            Err.Raise 5, , "Copia di recupero differente."
        End If
        If CBool(a.Visible) <> CBool(b.Visible) Or CBool(a.Enabled) <> CBool(b.Enabled) Then Err.Raise 5, , "Stato della copia differente."
        If a.Type = 1 Then
            If CStr(a.onAction) <> CStr(b.onAction) Then Err.Raise 5, , "Azione della copia differente."
        ElseIf a.Type = 10 Then
            ConfrontaCopie a.Controls, b.Controls
        End If
    Next i
End Sub

' Crea una barra nascosta "DBM_Recupero_..." con la copia di ogni barra
' coinvolta, da usare se l'applicazione fallisce.
Private Sub PreparaCopie(ByVal barre As Object, ByVal copie As Object)
    Dim Nome As Variant, nomeOriginale As String, nomeCopia As String
    Dim ctl As Object, destinazione As Object, nuovo As Object, i As Long, quanti As Long
    For Each Nome In barre.Keys
        nomeOriginale = CStr(Nome)
        mNumeroCopia = mNumeroCopia + 1
        nomeCopia = "DBM_Recupero_" & Format$(Now, "yyyymmdd_hhnnss") & "_" & CLng(Timer * 1000) & "_" & mNumeroCopia
        FaseVerifica "Copie: creazione " & nomeOriginale
        Set destinazione = Application.CommandBars.Add(nomeCopia, 1, False, True)
        copie.Add nomeOriginale, nomeCopia
        Set destinazione = Nothing
        Application.CommandBars(nomeCopia).Visible = False
        quanti = Application.CommandBars(nomeOriginale).Controls.Count
        For i = 1 To quanti
            FaseVerifica "Copie: " & nomeOriginale & ", controllo " & i
            Set ctl = Application.CommandBars(nomeOriginale).Controls(i)
            Set destinazione = Application.CommandBars(nomeCopia)
            Set nuovo = ctl.Copy(destinazione)
            Set nuovo = Nothing
            Set ctl = Nothing
            Set destinazione = Nothing
        Next i
        ConfrontaCopie Application.CommandBars(nomeOriginale).Controls, Application.CommandBars(nomeCopia).Controls
    Next Nome
End Sub

' Cancella le barre di recupero a fine lavoro.
Private Sub EliminaCopie(ByVal copie As Object)
    Dim k As Variant
    If copie Is Nothing Then Exit Sub
    For Each k In copie.Keys
        Application.CommandBars(CStr(copie.Item(CStr(k)))).Delete
    Next k
End Sub

' Rimette ogni barra com'era, ricopiandola dalla sua copia di recupero.
Private Sub RipristinaBarre(ByVal barre As Object, ByVal copie As Object)
    Dim k As Variant, nomeOriginale As String, nomeCopia As String
    Dim ctl As Object, destinazione As Object, nuovo As Object, i As Long, quanti As Long
    For Each k In copie.Keys
        nomeOriginale = CStr(k)
        nomeCopia = CStr(copie.Item(nomeOriginale))
        FaseVerifica "Recupero barra " & nomeOriginale
        Do While Application.CommandBars(nomeOriginale).Controls.Count > 0
            i = Application.CommandBars(nomeOriginale).Controls.Count
            Application.CommandBars(nomeOriginale).Controls(i).Delete
        Loop
        quanti = Application.CommandBars(nomeCopia).Controls.Count
        For i = 1 To quanti
            Set ctl = Application.CommandBars(nomeCopia).Controls(i)
            Set destinazione = Application.CommandBars(nomeOriginale)
            Set nuovo = ctl.Copy(destinazione)
            Set nuovo = Nothing
            Set ctl = Nothing
            Set destinazione = Nothing
        Next i
        ConfrontaCopie Application.CommandBars(nomeCopia).Controls, Application.CommandBars(nomeOriginale).Controls
    Next k
End Sub

' Livello della voce (1 = barra principale).
Private Function ProfonditaVoce(ByVal db As Object, ByVal idVoce As Long) As Long
    Dim rs As Object, corrente As Long, n As Long
    corrente = idVoce
    Do While corrente > 0
        Set rs = riga(db, corrente)
        corrente = CLng(Nz(rs!IdPadre, 0))
        rs.Close
        n = n + 1
        If n > 32 Then Err.Raise 5, , "Gerarchia non valida."
    Loop
    ProfonditaVoce = n
End Function

' Tag con cui la voce e' identificata durante l'applicazione.
Private Function TagOperativo(ByVal rs As Object, ByVal tagsOperativi As Object) As String
    If tagsOperativi.Exists(CStr(rs!Id)) Then
        TagOperativo = CStr(tagsOperativi.Item(CStr(rs!Id)))
    Else
        TagOperativo = TagEffettivo(rs)
    End If
End Function

' Contenitore in cui va la voce: la barra o il sottomenu del padre.
Private Function BarraDestinazione(ByVal db As Object, ByVal rs As Object, ByVal tagsOperativi As Object) As Object
    Dim padre As Long, ctl As Object, rsPadre As Object, tagPadre As String
    padre = CLng(Nz(rs!IdPadre, 0))
    If padre = 0 Then
        Set BarraDestinazione = Application.CommandBars(CStr(rs!nomeBarra))
    Else
        Set rsPadre = riga(db, padre)
        tagPadre = TagOperativo(rsPadre, tagsOperativi)
        rsPadre.Close
        Set ctl = Application.CommandBars(CStr(rs!nomeBarra)).FindControl(10, , tagPadre, , True)
        If ctl Is Nothing Then Err.Raise 5, , "Menu padre non trovato nella barra, ID " & padre
        Set BarraDestinazione = ctl.CommandBar
    End If
End Function

' Applica al controllo didascalia, suggerimento, separatore e azione.
Private Sub ApplicaProprieta(ByVal rs As Object, ByVal ctl As Object)
    If CLng(ctl.Type) <> 1 And CLng(ctl.Type) <> 10 Then Err.Raise 5, , "Proprieta non modificabili sul controllo ID " & rs!Id
    If Len(CStr(Nz(rs!captionNuova, ""))) > 0 Then ctl.Caption = CStr(rs!captionNuova)
    ctl.TooltipText = CStr(Nz(rs!TooltipText, ""))
    ctl.BeginGroup = CBool(Nz(rs!BeginGroup, False))
    If CLng(ctl.Type) = 1 Then ctl.onAction = CStr(Nz(rs!onAction, ""))
End Sub

' Dopo l'applicazione legge la posizione reale di ogni controllo
' (PercorsoIndici, PercorsoPopup, indice) per riscriverla in tabella.
Private Sub RaccogliPercorsi(ByVal controlli As Object, ByVal barra As String, _
    ByVal prefisso As String, ByVal percorsoPopup As String, ByVal tags As Object, ByVal percorsi As Object)
    Dim ctl As Object, chiave As String, Percorso As String, nuovoPopup As String, idVoce As String
    For Each ctl In controlli
        chiave = barra & "|" & CStr(ctl.tag)
        If Not tags.Exists(chiave) Then Err.Raise 5, , "Controllo non censito dopo l'applicazione."
        idVoce = CStr(tags.Item(chiave))
        If percorsi.Exists(idVoce) Then Err.Raise 5, , "Percorso duplicato, ID " & idVoce
        Percorso = IIf(Len(prefisso) = 0, "", prefisso & ".") & ctl.index
        percorsi.Add idVoce, Array(Percorso, percorsoPopup, CLng(ctl.index))
        If ctl.Type = 10 Then
            nuovoPopup = IIf(Len(percorsoPopup) = 0, "", percorsoPopup & "|") & CStr(ctl.Caption)
            RaccogliPercorsi ctl.Controls, barra, Percorso, nuovoPopup, tags, percorsi
        End If
    Next ctl
End Sub

' -----------------------------------------------------------------------------
' DBMMenuApplicaStruttura  (pulsanti "Verifica" / "Applica" dell'editor)
'   applica = False: verifica e piano nel log, nessuna modifica.
'   applica = True : porta la barra a coincidere con la tabella (vedi in
'                    testa al modulo). In caso di errore la barra torna
'                    com'era e il messaggio indica fase, voce e log.
' -----------------------------------------------------------------------------
Public Sub DBMMenuApplicaStruttura(Optional ByVal applica As Boolean = False)
    Dim db As Object, ws As Object, rs As Object, ctl As Object, destinazione As Object
    Dim oggetti As Object, barre As Object, copie As Object, tags As Object, livelli As Object
    Dim assenti As Object, tagsOperativi As Object, origini As Collection
    Dim percorsi As Object, datiPercorso As Variant, statoCorrente As String
    Dim Livello As Long, Nome As Variant, tag As String, chiave As String, idVoce As String
    Dim transazione As Boolean, iniziata As Boolean, commessa As Boolean
    Dim log As Object, fs As Object, percorsoLog As String, operazione As String, esito As String
    Dim Numero As Long, Descrizione As String, fonte As String, faseErrore As String
    Dim voceErrore As Long, erroreRipristino As Long, erroreVista As Long, descrizioneVista As String

    ' Un tentativo concorrente non deve eseguire il cleanup dell'operazione proprietaria.
    RichiediGestione
    On Error GoTo errore
    mApplicazione = True
    mLogOperazione = ""
    FaseVerifica "Inizializzazione verifica"
    ApriArchivioMenu ws, db
    Set oggetti = Dizionario()
    Set barre = Dizionario()
    Set copie = Dizionario()
    Set tags = Dizionario()
    Set livelli = Dizionario()
    Set assenti = Dizionario()
    Set tagsOperativi = Dizionario()
    Set fs = CreateObject("Scripting.FileSystemObject")
    percorsoLog = fs.BuildPath(CurrentProject.path, "DBMMenu_Piano_" & Format$(Now, "yyyymmdd_hhnnss") & ".txt")
    Set log = fs.CreateTextFile(percorsoLog, True, True)
    ValidaGerarchia db
    RisolviInventario db, oggetti, barre, assenti
    Set rs = db.OpenRecordset("SELECT * FROM " & TABELLA & " WHERE StatoVoce<>'ELIMINATA' ORDER BY ID", 4)
    Do Until rs.EOF
        FaseVerifica "Piano: lettura voce", CLng(rs!Id)
        livelli.Add CStr(rs!Id), ProfonditaVoce(db, CLng(rs!Id))
        operazione = stato(rs)
        If assenti.Exists(CStr(rs!Id)) Then operazione = "DA_ELIMINARE - controllo gia assente"
        If operazione = "ATTIVA" Then operazione = IIf(UCase$(Nz(rs!AzioneManutenzione, "")) = "AGGIORNA", "AGGIORNA", "ORDINE/STATO")
        log.WriteLine rs!Id & " | " & operazione & " | " & DBMMenuPercorsoVoce(CLng(rs!Id)) & _
            " | Padre=" & Nz(rs!IdPadre, 0) & " | Ordine=" & rs!OrdineVisualizzazione
        If DBMMenuVoceProtetta(rs) And UCase$(Nz(rs!AzioneManutenzione, "")) = "AGGIORNA" Then Err.Raise 5, , "Modifica di una voce riservata."
        If stato(rs) = "NUOVA" Or UCase$(Nz(rs!AzioneManutenzione, "")) = "AGGIORNA" Then
            If CLng(rs!TipoControlloCodice) <> 1 And CLng(rs!TipoControlloCodice) <> 10 Then Err.Raise 5, , "Tipo non modificabile, ID " & rs!Id
            If Len(CStr(Nz(rs!captionNuova, rs!Caption))) = 0 Then Err.Raise 5, , "Descrizione mancante."
            If Len(CStr(Nz(rs!captionNuova, ""))) > 255 Or Len(CStr(Nz(rs!TooltipText, ""))) > 255 Then Err.Raise 5, , "Testo oltre 255 caratteri."
        End If
        rs.MoveNext
    Loop
    rs.Close
    Set rs = Nothing
    If Not applica Then
        log.WriteLine "VERIFICA COMPLETATA. Nessuna modifica applicata al menu."
        log.Close
        Set log = Nothing
        GoTo Uscita
    End If
    log.Close
    Set log = Nothing
    mLogOperazione = percorsoLog
    ' Dopo la verifica restano soltanto nomi e identificativi, non riferimenti Office.
    For Each Nome In oggetti.Keys
        oggetti.Remove CStr(Nome)
        oggetti.Add CStr(Nome), True
    Next Nome
    For Each Nome In barre.Keys
        barre.Remove CStr(Nome)
        barre.Add CStr(Nome), True
    Next Nome
    FaseVerifica "Applicazione: sospensione elenchi"
    SospendiElenchi origini
    FaseVerifica "Applicazione: copie di recupero"
    PreparaCopie barre, copie
    iniziata = True

    ' Tutte le modifiche Office precedono la transazione DAO di scrittura.
    FaseVerifica "Applicazione: identificativi dei controlli"
    Set rs = db.OpenRecordset("SELECT * FROM " & TABELLA & " WHERE " & DBMMenuFiltroPresenti() & " ORDER BY ID", 4)
    Do Until rs.EOF
        If oggetti.Exists(CStr(rs!Id)) Then
            FaseVerifica "Applicazione: identificativo controllo", CLng(rs!Id)
            Set ctl = DBMMenuRisolvi(rs, esito)
            If ctl Is Nothing Then Err.Raise 5, , "Controllo non risolto dopo la copia: " & esito
            tag = CStr(ctl.tag)
            If Len(tag) = 0 Then tag = TagEffettivo(rs)
            ctl.tag = tag
            tagsOperativi.Add CStr(rs!Id), tag
            Set ctl = Nothing
        ElseIf Not assenti.Exists(CStr(rs!Id)) Then
            Err.Raise 5, , "Controllo non risolto, ID " & rs!Id
        End If
        rs.MoveNext
    Loop
    rs.Close
    Set rs = Nothing
    FaseVerifica "Applicazione: nuovi controlli"
    For Livello = 1 To 32
        Set rs = db.OpenRecordset("SELECT * FROM " & TABELLA & " WHERE StatoVoce='NUOVA' ORDER BY ID", 4)
        Do Until rs.EOF
            If CLng(livelli(CStr(rs!Id))) = Livello Then
                FaseVerifica "Applicazione: nuovo controllo", CLng(rs!Id)
                Set destinazione = BarraDestinazione(db, rs, tagsOperativi)
                Set ctl = destinazione.Controls.Add(CLng(rs!TipoControlloCodice), , , , False)
                tag = TagEffettivo(rs)
                ctl.tag = tag
                ctl.Caption = CStr(Nz(rs!captionNuova, rs!Caption))
                ApplicaProprieta rs, ctl
                tagsOperativi.Add CStr(rs!Id), tag
                oggetti.Add CStr(rs!Id), True
                Set ctl = Nothing
                Set destinazione = Nothing
            End If
            rs.MoveNext
        Loop
        rs.Close
        Set rs = Nothing
    Next Livello
    FaseVerifica "Applicazione: riordino e proprieta"
    For Livello = 1 To 32
        Set rs = db.OpenRecordset("SELECT * FROM " & TABELLA & " WHERE StatoVoce IN ('ATTIVA','NUOVA') " & _
            "ORDER BY NomeBarra,IDPadre,OrdineVisualizzazione,ID", 4)
        Set tags = Dizionario()
        Do Until rs.EOF
            If CLng(livelli(CStr(rs!Id))) = Livello Then
                FaseVerifica "Applicazione: posizione e proprieta", CLng(rs!Id)
                chiave = CStr(rs!nomeBarra) & "|" & CLng(Nz(rs!IdPadre, 0))
                If Not tags.Exists(chiave) Then tags.Add chiave, 0&
                tags(chiave) = CLng(tags(chiave)) + 1
                tag = TagOperativo(rs, tagsOperativi)
                Set destinazione = BarraDestinazione(db, rs, tagsOperativi)
                Set ctl = Application.CommandBars(CStr(rs!nomeBarra)).FindControl(, , tag, , True)
                If ctl Is Nothing Then Err.Raise 5, , "Controllo perso durante il riordino."
                If Not (ctl.Parent Is destinazione) Or CLng(ctl.index) <> CLng(tags(chiave)) Then
                    If CLng(tags(chiave)) > destinazione.Controls.Count Then
                        ctl.Move destinazione
                    Else
                        ctl.Move destinazione, CLng(tags(chiave))
                    End If
                End If
                Set ctl = Nothing
                Set destinazione = Nothing
                Set ctl = Application.CommandBars(CStr(rs!nomeBarra)).FindControl(, , tag, , True)
                If ctl Is Nothing Then Err.Raise 5, , "Controllo non trovato dopo lo spostamento."
                If CBool(Nz(rs!DaGestire, False)) And UCase$(Nz(rs!AzioneManutenzione, "")) = "AGGIORNA" Then ApplicaProprieta rs, ctl
                Set ctl = Nothing
            End If
            rs.MoveNext
        Loop
        rs.Close
        Set rs = Nothing
    Next Livello
    FaseVerifica "Applicazione: eliminazioni"
    For Livello = 32 To 1 Step -1
        Set rs = db.OpenRecordset("SELECT * FROM " & TABELLA & " WHERE StatoVoce='DA_ELIMINARE' ORDER BY ID DESC", 4)
        Do Until rs.EOF
            If CLng(livelli(CStr(rs!Id))) = Livello Then
                idVoce = CStr(rs!Id)
                FaseVerifica "Applicazione: eliminazione controllo", CLng(rs!Id)
                If oggetti.Exists(idVoce) Then
                    tag = TagOperativo(rs, tagsOperativi)
                    Set ctl = Application.CommandBars(CStr(rs!nomeBarra)).FindControl(, , tag, , True)
                    If ctl Is Nothing Then Err.Raise 5, , "Controllo perso prima della rimozione."
                    ctl.Delete
                    Set ctl = Nothing
                    oggetti.Remove idVoce
                End If
            End If
            rs.MoveNext
        Loop
        rs.Close
        Set rs = Nothing
    Next Livello

    ' Legge i percorsi fisici prima di aprire l'unico cursore di scrittura.
    FaseVerifica "Configurazione: raccolta identificativi"
    Set tags = Dizionario()
    Set percorsi = Dizionario()
    Set rs = db.OpenRecordset("SELECT * FROM " & TABELLA & " WHERE StatoVoce IN ('ATTIVA','NUOVA')", 4)
    Do Until rs.EOF
        If Not tagsOperativi.Exists(CStr(rs!Id)) Then Err.Raise 5, , "Identificativo operativo assente, ID " & rs!Id
        tags.Add CStr(rs!nomeBarra) & "|" & CStr(tagsOperativi.Item(CStr(rs!Id))), CLng(rs!Id)
        rs.MoveNext
    Loop
    rs.Close
    Set rs = Nothing
    For Each Nome In barre.Keys
        FaseVerifica "Configurazione: raccolta percorsi " & CStr(Nome)
        Set destinazione = Application.CommandBars(CStr(Nome))
        RaccogliPercorsi destinazione.Controls, CStr(Nome), "", "", tags, percorsi
        Set destinazione = Nothing
    Next Nome
    If percorsi.Count <> tags.Count Then Err.Raise 5, , "Conteggio dei percorsi non coerente con la configurazione."

    ' Permette al motore di rilasciare le letture non piu necessarie degli elenchi.
    FaseVerifica "Configurazione: rilascio letture"
    DBEngine.Idle
    FaseVerifica "Configurazione: apertura cursore unico"
    Set rs = db.OpenRecordset("SELECT * FROM " & TABELLA & " WHERE StatoVoce<>'ELIMINATA' ORDER BY ID", 2)
    rs.LockEdits = False
    FaseVerifica "Configurazione: inizio transazione"
    ws.BeginTrans
    transazione = True
    Do Until rs.EOF
        idVoce = CStr(rs!Id)
        statoCorrente = stato(rs)
        FaseVerifica "Configurazione: preparazione riga", CLng(rs!Id)
        If statoCorrente <> "DA_ELIMINARE" Then
            If Not percorsi.Exists(idVoce) Then Err.Raise 5, , "Percorso non raccolto, ID " & idVoce
            datiPercorso = percorsi.Item(idVoce)
        End If
        FaseVerifica "Configurazione: Edit", CLng(rs!Id)
        rs.Edit
        If statoCorrente = "DA_ELIMINARE" Then
            rs!StatoVoce = "ELIMINATA"
            rs!DaGestire = False
            rs!AzioneManutenzione = "NESSUNA"
        Else
            rs!TagNuovo = CStr(tagsOperativi.Item(idVoce))
            rs!tagVoce = CStr(tagsOperativi.Item(idVoce))
            rs!PercorsoIndici = CStr(datiPercorso(0))
            rs!percorsoPopup = CStr(datiPercorso(1))
            rs!indice = CLng(datiPercorso(2))
            rs!OrdineVisualizzazione = CLng(datiPercorso(2))
            rs!StatoVoce = "ATTIVA"
            rs!AzioneManutenzione = "STATO"
        End If
        FaseVerifica "Configurazione: Update", CLng(rs!Id)
        rs.Update
        rs.MoveNext
    Loop
    FaseVerifica "Configurazione: conferma transazione"
    ws.CommitTrans
    transazione = False
    commessa = True
    rs.Close
    Set rs = Nothing
    ScriviTraccia percorsoLog, "APPLICAZIONE COMPLETATA. Barra e configurazione aggiornate."
    GoTo Uscita

errore:
    Numero = Err.Number
    Descrizione = Err.Description
    fonte = Err.Source
    faseErrore = mFaseVerifica
    voceErrore = mVoceVerifica
    ' Resume disattiva l'handler prima di chiamare il codice di recupero.
    Resume GestisciErrore

GestisciErrore:
    On Error Resume Next
    If Not log Is Nothing Then log.Close
    Set log = Nothing
    ScriviTraccia percorsoLog, "ERRORE ORIGINALE | " & Numero & " | " & fonte & " | " & Descrizione & _
        " | Fase=" & faseErrore & " | ID=" & voceErrore
    If transazione Then ws.Rollback
    transazione = False
    If Not rs Is Nothing Then rs.Close
    Set rs = Nothing
    If iniziata And Not commessa Then
        Err.Clear
        RipristinaBarre barre, copie
        erroreRipristino = Err.Number
        If erroreRipristino <> 0 Then ScriviTraccia percorsoLog, "RECUPERO INCOMPLETO | " & erroreRipristino
    End If
    GoTo Uscita

Uscita:
    On Error Resume Next
    If applica Then ScriviTraccia percorsoLog, "USCITA: pulizia risorse e ripristino elenchi."
    If transazione Then ws.Rollback
    If Not rs Is Nothing Then rs.Close
    If Not log Is Nothing Then log.Close
    If erroreRipristino = 0 Then EliminaCopie copie
    If Not db Is Nothing Then db.Close
    Set db = Nothing
    If Not ws Is Nothing Then ws.Close
    Set ws = Nothing
    mApplicazione = False
    Err.Clear
    RipristinaElenchi origini
    erroreVista = Err.Number
    descrizioneVista = Err.Description
    If applica Then ScriviTraccia percorsoLog, "USCITA: risorse rilasciate; tentativo di ripristino elenchi terminato."
    mLogOperazione = ""
    On Error GoTo 0
    If Numero <> 0 Then
        Descrizione = Descrizione & vbCrLf & "Fase: " & faseErrore
        If voceErrore > 0 Then Descrizione = Descrizione & " | ID " & voceErrore
        If Len(fonte) > 0 Then Descrizione = Descrizione & vbCrLf & "Origine: " & fonte
        If erroreRipristino <> 0 Then Descrizione = Descrizione & vbCrLf & "Recupero incompleto: conservare la sessione Access aperta."
        If Len(percorsoLog) > 0 Then Descrizione = Descrizione & vbCrLf & "Log: " & percorsoLog
        Err.Raise Numero, "DBMMenuApplicaStruttura", Descrizione
    End If
    If erroreVista <> 0 Then Err.Raise erroreVista, "DBMMenuApplicaStruttura", _
        IIf(commessa, "Struttura applicata. ", "") & "Errore nel ripristino degli elenchi: " & descrizioneVista
    If applica Then
        If Not DBMMenuAggiornaStato() Then
            ScriviTraccia percorsoLog, "AVVISO | Struttura applicata, aggiornamento stato non completato."
            MsgBox "Struttura applicata; verificare il messaggio sull'aggiornamento dello stato.", vbExclamation
        End If
        ScriviTraccia percorsoLog, "FINE MOTORE: terminato anche l'aggiornamento dello stato."
    Else
        MsgBox "Verifica completata. Nessuna modifica applicata al menu." & vbCrLf & percorsoLog, vbInformation
    End If
    Debug.Print percorsoLog
End Sub

' Quante volte il Tag compare nella barra (sottomenu compresi).
Private Function ContaTagVoce(ByVal controlli As Object, ByVal tag As String) As Long
    Dim ctl As Object, n As Long
    For Each ctl In controlli
        If StrComp(CStr(ctl.tag), tag, vbTextCompare) = 0 Then n = n + 1
        If ctl.Type = 10 Then n = n + ContaTagVoce(ctl.Controls, tag)
    Next ctl
    ContaTagVoce = n
End Function

' -----------------------------------------------------------------------------
' DBMMenuAggiungiVoceDaCodice
'   Per le procedure di installazione (es. nuove funzioni che hanno bisogno
'   di voci di menu): aggiunge in tabella una voce NUOVA in fondo al menu
'   che ha il Tag tagPadre, come farebbe l'editor con "Nuovo comando".
'   La barra NON cambia: dopo una o piu' aggiunte chiamare
'   DBMMenuApplicaStruttura True (o premere Applica nell'editor).
'   Se nella stessa barra esiste gia' una voce non eliminata con la stessa
'   azione, non aggiunge niente e restituisce l'ID esistente (si puo'
'   rilanciare senza creare doppioni).
'   Parametri:
'     barra                  nome della barra (es. NOME_BARRA_MENU)
'     tagPadre               Tag del menu che conterra' la voce
'     testoVoce              testo della voce
'     azioneVoce             es. "=CreaIndiceOnline()"
'     tooltipVoce            testo del suggerimento (facoltativo)
'     gruppoVoce             True = separatore prima della voce
'     conManifestazione      True = solo con una localita' scelta
'     conManutenzione        True = solo in manutenzione
'     nascondiVoce           True = nascosta (non solo grigia) se non disponibile
'   Restituisce l'ID della voce in tabella.
' -----------------------------------------------------------------------------
Public Function DBMMenuAggiungiVoceDaCodice(ByVal barra As String, ByVal tagPadre As String, _
    ByVal testoVoce As String, ByVal azioneVoce As String, _
    Optional ByVal tooltipVoce As String = "", Optional ByVal gruppoVoce As Boolean = False, _
    Optional ByVal conManifestazione As Boolean = False, _
    Optional ByVal conManutenzione As Boolean = False, _
    Optional ByVal nascondiVoce As Boolean = True) As Long
    Dim db As Object, ws As Object, rs As Object, rsPadre As Object
    Dim padre As Long, idVoce As Long, transazione As Boolean
    Dim Numero As Long, descrErrore As String
    On Error GoTo errore
    RichiediGestione
    testoVoce = Trim$(testoVoce)
    azioneVoce = Trim$(azioneVoce)
    If Len(testoVoce) = 0 Or Len(testoVoce) > 255 Then Err.Raise 5, , "Descrizione: da 1 a 255 caratteri."
    If Len(azioneVoce) = 0 Or Len(azioneVoce) > 255 Then Err.Raise 5, , "Azione: da 1 a 255 caratteri."
    If Len(tooltipVoce) > 255 Then Err.Raise 5, , "Suggerimento: massimo 255 caratteri."
    ApriArchivioMenu ws, db

    ' Voce gia' presente con la stessa azione: niente doppioni.
    Set rs = db.OpenRecordset("SELECT ID FROM " & TABELLA & " WHERE NomeBarra=" & TestoSql(barra) & _
        " AND OnAction=" & TestoSql(azioneVoce) & " AND StatoVoce<>'ELIMINATA'", 4)
    If Not rs.EOF Then
        DBMMenuAggiungiVoceDaCodice = CLng(rs!Id)
        rs.Close
        Set rs = Nothing
        ChiudiArchivioMenu ws, db
        Exit Function
    End If
    rs.Close
    Set rs = Nothing

    ' Menu padre: per Tag, deve essere un menu attivo (o nuovo) della barra.
    Set rsPadre = db.OpenRecordset("SELECT * FROM " & TABELLA & " WHERE NomeBarra=" & TestoSql(barra) & _
        " AND (TagNuovo=" & TestoSql(tagPadre) & " OR TagVoce=" & TestoSql(tagPadre) & _
        " OR TagOriginale=" & TestoSql(tagPadre) & ") AND StatoVoce IN ('ATTIVA','NUOVA')", 4)
    If rsPadre.EOF Then Err.Raise 5, , "Menu padre non trovato: " & tagPadre
    If CLng(rsPadre!TipoControlloCodice) <> 10 Then Err.Raise 5, , "Il padre deve essere un menu: " & tagPadre
    If DBMMenuVoceProtetta(rsPadre) Then Err.Raise 5, , "Non si possono aggiungere voci in un menu riservato."
    padre = CLng(rsPadre!Id)
    rsPadre.MoveNext
    If Not rsPadre.EOF Then Err.Raise 5, , "Tag del menu padre non univoco: " & tagPadre
    rsPadre.Close
    Set rsPadre = Nothing

    ws.BeginTrans
    transazione = True
    Set rs = db.OpenRecordset(TABELLA, 2)
    rs.AddNew
    rs!nomeBarra = barra
    rs!TipoControlloCodice = 1
    rs!Caption = testoVoce
    rs!captionNuova = testoVoce
    rs!StatoVoce = "NUOVA"
    rs!VisibileRilevato = True
    rs!AbilitatoRilevato = True
    rs!IdPadre = padre
    rs!OrdineVisualizzazione = OrdineSuccessivo(db, barra, padre)
    rs!onAction = azioneVoce
    rs!TooltipText = tooltipVoce
    rs!BeginGroup = gruppoVoce
    rs!RichiedeManifestazione = conManifestazione
    rs!SoloInManutenzione = conManutenzione
    rs!NascondiSeNonAbilitata = nascondiVoce
    rs!VisibileBase = True
    rs!AbilitatoBase = True
    rs!DaGestire = True
    rs!AzioneManutenzione = "AGGIORNA"
    rs.Update
    ' Tag definitivo "DBM_Voce_<ID>", come per le voci create dall'editor.
    rs.Bookmark = rs.LastModified
    idVoce = CLng(rs!Id)
    rs.Edit
    rs!TagNuovo = "DBM_Voce_" & idVoce
    rs!tagVoce = rs!TagNuovo
    rs.Update
    rs.Close
    Set rs = Nothing
    ValidaGerarchia db
    ws.CommitTrans
    transazione = False
    ChiudiArchivioMenu ws, db
    DBMMenuAggiungiVoceDaCodice = idVoce
    Exit Function
errore:
    Numero = Err.Number
    descrErrore = Err.Description
    On Error Resume Next
    If transazione Then ws.Rollback
    If Not rs Is Nothing Then rs.Close
    If Not rsPadre Is Nothing Then rsPadre.Close
    ChiudiArchivioMenu ws, db
    On Error GoTo 0
    Err.Raise Numero, "DBMMenuAggiungiVoceDaCodice", descrErrore
End Function
