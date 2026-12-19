Attribute VB_Name = "modDBMGestioneMenu"
Option Compare Database
Option Explicit
' =============================================================================
' modDBMGestioneMenu
'
' SCOPO
'   Stato "dinamico" del menu dell'applicativo (barra legacy CommandBar).
'   Le regole stanno nella tabella locale TabMenuLegacyConfig, una riga per
'   ogni controllo della barra. Le righe con DaGestire = True vengono
'   ricalcolate a ogni chiamata di DBMMenuAggiornaStato:
'     - RichiedeManifestazione : disponibile solo con una localita' scelta
'                                nella maschera ImpostaLocalitaMeeting;
'     - SoloInManutenzione     : disponibile solo in modalita' manutenzione
'                                (proprieta' AllowBypassKey = True);
'     - regola del programma   : DBMMenuRegolaApplicativa (nel modulo delle
'                                costanti del programma), per i casi che le
'                                due regole sopra non coprono (es. UISP);
'     - NascondiSeNonAbilitata : se la voce non e' disponibile viene
'                                nascosta; altrimenti resta visibile ma
'                                disabilitata (grigia);
'     - VisibileBase/AbilitatoBase : stato di partenza della voce.
'   Le righe con DaGestire = False non vengono toccate: restano come sono
'   salvate nella barra.
'
'   Qui ci sono anche la risoluzione riga -> controllo (DBMMenuRisolvi), la
'   verifica completa con log (DBMMenuVerifica) e l'ingresso dell'editor
'   (DBMMenuApplicaConfigurazione). La modifica della struttura (nuove voci,
'   spostamenti, rimozioni) e' nel modulo modDBMMenuStruttura.
'
' QUANDO VIENE CHIAMATO
'   - Inizio.Form_Activate (e Form_Load tramite modManutenzione in DBMaster);
'   - ImpostaLocalitaMeeting: dopo la scelta della localita'
'     (DBMMenuSelezioneCambiata) e alla chiusura (DBMMenuChiudiManifestazione);
'   - attivazione/disattivazione della manutenzione;
'   - fine di DBMMenuApplicaStruttura (dopo aver cambiato la barra).
'
' SICUREZZA
'   Prima risolve e controlla TUTTE le righe, poi cambia la barra. Se
'   qualcosa va storto a meta', rimette Visible/Enabled come erano.
'
' MODULO COMUNE: deve restare identico in DBMaster e DBMeeting. Le parti
' diverse tra i due programmi stanno nel modulo delle costanti del programma
' (DBMaster: modCostantiApplicativo; DBMeeting: modDBMCostanti):
'   NOME_BARRA_MENU, NOME_APPLICATIVO, DBMMenuRegolaApplicativa.
'
' Solo late binding (CommandBar e DAO dichiarati As Object).
'
' REGISTRO MODIFICHE
'   27/11/2026  Versione DBMeeting (gestione strutturale del menu, rev. 3218).
'   19/12/2026  Portato in DBMaster come modulo comune: commenti, regola del
'               programma DBMMenuRegolaApplicativa nel calcolo della
'               disponibilita'. Da riportare identico in DBMeeting dopo la
'               Coppa Brema del 20/12 (insieme allo stub della regola).
' =============================================================================

Private Const tabella As String = "TabMenuLegacyConfig"

' True tra la chiusura della maschera ImpostaLocalitaMeeting e la scelta di
' una nuova localita': durante la chiusura la maschera e' ancora caricata e
' risulterebbe "manifestazione attiva", quindi il flag la forza a chiusa.
Private mManifestazioneInChiusura As Boolean

' -----------------------------------------------------------------------------
' DBMMenuManifestazioneAttiva
'   True se la maschera ImpostaLocalitaMeeting e' aperta e ha una localita'
'   scelta (CercaLocalita non vuota). ChrW(224) = "a" accentata, per non
'   dipendere dalla codifica del file sorgente.
' -----------------------------------------------------------------------------
Public Function DBMMenuManifestazioneAttiva() As Boolean
    If mManifestazioneInChiusura Then Exit Function
    If Not CurrentProject.AllForms("ImpostaLocalit" & ChrW(224) & "Meeting").IsLoaded Then Exit Function
    DBMMenuManifestazioneAttiva = Not IsNull(Forms("ImpostaLocalit" & ChrW(224) & "Meeting") _
        .Controls("CercaLocalit" & ChrW(224)).Value)
End Function

' -----------------------------------------------------------------------------
' DBMMenuManutenzioneAttiva
'   True se la modalita' manutenzione e' attiva, cioe' se la proprieta' del
'   database AllowBypassKey vale True (tasto Shift all'apertura abilitato).
'   Errore 3270 = proprieta' assente: manutenzione non attiva.
' -----------------------------------------------------------------------------
Public Function DBMMenuManutenzioneAttiva() As Boolean
    Dim db As Object
    On Error GoTo errore
    Set db = CurrentDb
    DBMMenuManutenzioneAttiva = CBool(db.Properties("AllowBypassKey").Value)
    Exit Function
errore:
    If Err.Number <> 3270 Then Err.Raise Err.Number, "DBMMenuManutenzioneAttiva", Err.Description
End Function

' -----------------------------------------------------------------------------
' DBMMenuSelezioneCambiata
'   Da chiamare quando in ImpostaLocalitaMeeting si sceglie una localita'
'   (o si apre la maschera): toglie il flag di chiusura e ricalcola il menu.
' -----------------------------------------------------------------------------
Public Sub DBMMenuSelezioneCambiata()
    mManifestazioneInChiusura = False
    Call DBMMenuAggiornaStato
End Sub

' -----------------------------------------------------------------------------
' DBMMenuChiudiManifestazione
'   Da chiamare all'inizio di ImpostaLocalitaMeeting.Form_Close: da qui in
'   poi le voci "RichiedeManifestazione" risultano non disponibili.
' -----------------------------------------------------------------------------
Public Sub DBMMenuChiudiManifestazione()
    mManifestazioneInChiusura = True
    Call DBMMenuAggiornaStato
End Sub

' -----------------------------------------------------------------------------
' DBMMenuAggiornaStato
'   Ricalcola Visible/Enabled delle voci con DaGestire = True.
'   Restituisce True se e' andato tutto bene (o se e' in corso un'applicazione
'   della struttura, che a fine lavoro richiama questa funzione da sola).
'   In caso di errore rimette lo stato precedente e mostra un messaggio:
'   non blocca mai l'apertura del programma.
' -----------------------------------------------------------------------------
Public Function DBMMenuAggiornaStato() As Boolean
    Dim db As Object, rs As Object, ctl As Object, esito As String
    Dim attiva As Boolean, manutenzione As Boolean, disponibile As Boolean
    Dim controlli As New Collection, valori As New Collection, precedenti As New Collection
    Dim dati As Variant, i As Long, Numero As Long, Descrizione As String, iniziati As Long
    On Error GoTo errore
    ' Durante DBMMenuApplicaStruttura la barra viene ricostruita: non si tocca.
    If DBMMenuOperazioneInCorso() Then
        DBMMenuAggiornaStato = True
        Exit Function
    End If

    attiva = DBMMenuManifestazioneAttiva()
    manutenzione = DBMMenuManutenzioneAttiva()
    Set db = CurrentDb
    ' 4 = dbOpenSnapshot. DBMMenuFiltroPresenti esclude le voci eliminate
    ' e quelle nuove non ancora create nella barra.
    Set rs = db.OpenRecordset("SELECT * FROM [" & tabella & "] WHERE DaGestire=True AND " & DBMMenuFiltroPresenti() & " ORDER BY ID", 4)

    ' FASE 1: risolve ogni riga nel suo controllo e calcola il nuovo stato,
    ' senza cambiare ancora nulla.
    Do Until rs.EOF
        If Not VoceRiservata(rs) Then
            Set ctl = DBMMenuRisolvi(rs, esito)
            If ctl Is Nothing Then Err.Raise vbObjectError + 3000, , "ID " & rs!Id & ": " & esito
            ' Si gestiscono solo comandi (1) e menu a tendina (10).
            If ctl.Type <> 1 And ctl.Type <> 10 Then Err.Raise 5, , "Controllo speciale ID " & rs!Id
            disponibile = True
            If CBool(Nz(rs!RichiedeManifestazione, False)) Then disponibile = disponibile And attiva
            If CBool(Nz(rs!SoloInManutenzione, False)) Then disponibile = disponibile And manutenzione
            ' Regola propria del programma (vedi modulo delle costanti).
            If disponibile Then disponibile = DBMMenuRegolaApplicativa(rs)
            ' dati(0) = Visible, dati(1) = Enabled
            dati = Array(CBool(Nz(rs!VisibileBase, True)), CBool(Nz(rs!AbilitatoBase, True)) And disponibile)
            If CBool(Nz(rs!NascondiSeNonAbilitata, False)) And Not disponibile Then dati(0) = False
            controlli.Add ctl
            valori.Add dati
            precedenti.Add Array(ctl.Visible, ctl.Enabled)
        End If
        rs.MoveNext
    Loop
    rs.Close

    ' FASE 2: applica. "iniziati" serve al ripristino in caso di errore.
    For i = 1 To controlli.Count
        iniziati = i
        Set ctl = controlli(i)
        dati = valori(i)
        ctl.Enabled = dati(1)
        ctl.Visible = dati(0)
    Next i
    DBMMenuAggiornaStato = True
    Exit Function

errore:
    Numero = Err.Number
    Descrizione = Err.Description
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close
    ' Rimette lo stato precedente dei controlli gia' cambiati.
    For i = iniziati To 1 Step -1
        Set ctl = controlli(i)
        dati = precedenti(i)
        ctl.Visible = dati(0)
        ctl.Enabled = dati(1)
    Next i
    On Error GoTo 0
    RegistraEvento "DBMMenuAggiornaStato", "Errore " & Numero & ": " & Descrizione
    MsgBox "Aggiornamento menu interrotto (" & Numero & ")." & vbCrLf & Descrizione, vbExclamation
End Function

' -----------------------------------------------------------------------------
' DBMMenuRisolvi
'   Trova nella barra il controllo descritto dalla riga rs.
'   1) per identificativo (Tag): TagNuovo, poi TagVoce, poi TagOriginale;
'      il Tag deve comparire una volta sola nella barra;
'   2) se non c'e' Tag, per posizione (PercorsoIndici, es. "3.2" = secondo
'      controllo del terzo menu), controllando anche la didascalia.
'   Restituisce il controllo, oppure Nothing con il motivo in "esito".
'   Non modifica niente.
' -----------------------------------------------------------------------------
Public Function DBMMenuRisolvi(ByVal rs As Object, ByRef esito As String) As Object
    Dim barra As Object, candidato As Object, controlli As Object
    Dim parti As Variant, parte As Variant, indice As Long, tag As String, n As Long
    Dim Titolo As String, trovatoDaTag As Boolean
    On Error GoTo errore
    Set barra = Application.CommandBars(CStr(rs!nomeBarra))
    tag = CStr(Nz(rs!TagNuovo, ""))
    If Len(tag) = 0 Then tag = CStr(Nz(rs!tagVoce, ""))
    If Len(tag) = 0 Then tag = CStr(Nz(rs!TagOriginale, ""))
    If Len(tag) > 0 Then
        CercaTag barra.Controls, tag, candidato, n
        If n > 1 Then
            esito = "Tag duplicato: " & tag
            Exit Function
        End If
    End If
    trovatoDaTag = Not candidato Is Nothing
    If candidato Is Nothing Then
        ' Ricerca per posizione: ogni numero e' l'indice dentro il livello.
        parti = Split(CStr(Nz(rs!PercorsoIndici, "")), ".")
        Set controlli = barra.Controls
        For indice = LBound(parti) To UBound(parti)
            If Not IsNumeric(parti(indice)) Then Err.Raise 5, , "Percorso numerico assente."
            n = CLng(parti(indice))
            If n < 1 Or n > controlli.Count Then Err.Raise 5, , "Posizione assente nella barra."
            Set candidato = controlli(n)
            If indice < UBound(parti) Then
                If candidato.Type <> 10 Then Err.Raise 5, , "Il percorso attraversa un controllo non popup."
                Set controlli = candidato.Controls
            End If
        Next indice
    End If
    If CLng(candidato.Type) <> CLng(rs!TipoControlloCodice) Then Err.Raise 5, , "Tipo controllo differente."
    Titolo = NormalizzaCaption(CStr(candidato.Caption))
    ' Trovato per posizione: la didascalia deve coincidere (originale o nuova).
    If Not trovatoDaTag Then
        If Titolo <> NormalizzaCaption(CStr(Nz(rs!Caption, ""))) And _
            Titolo <> NormalizzaCaption(CStr(Nz(rs!captionNuova, ""))) Then
            Err.Raise 5, , "Didascalia differente: " & candidato.Caption
        End If
    End If
    ' Se il controllo ha un Tag deve essere uno di quelli della riga.
    tag = CStr(Nz(candidato.tag, ""))
    If Len(tag) > 0 Then
        If StrComp(tag, CStr(Nz(rs!TagOriginale, "")), vbTextCompare) <> 0 And _
           StrComp(tag, CStr(Nz(rs!tagVoce, "")), vbTextCompare) <> 0 And _
           StrComp(tag, CStr(Nz(rs!TagNuovo, "")), vbTextCompare) <> 0 Then
            Err.Raise 5, , "Tag inatteso."
        End If
    End If
    Set DBMMenuRisolvi = candidato
    esito = "OK"
    Exit Function
errore:
    esito = CStr(Err.Number) & " - " & Err.Description
End Function

' Cerca il Tag in tutta la barra (anche nei sottomenu); n = quante volte c'e'.
Private Sub CercaTag(ByVal controlli As Object, ByVal tag As String, ByRef trovato As Object, ByRef n As Long)
    Dim ctl As Object
    For Each ctl In controlli
        If StrComp(CStr(ctl.tag), tag, vbTextCompare) = 0 Then
            Set trovato = ctl
            n = n + 1
        End If
        If ctl.Type = 10 Then CercaTag ctl.Controls, tag, trovato, n
    Next ctl
End Sub

' Didascalia confrontabile: senza "&" (tasto rapido) e "...", maiuscola.
Private Function NormalizzaCaption(ByVal testo As String) As String
    NormalizzaCaption = UCase$(Trim$(Replace(Replace(testo, "&", ""), "...", "")))
End Function

' Voci della protezione (menu "Tasto Shift"): non si toccano mai da qui.
Private Function VoceRiservata(ByVal rs As Object) As Boolean
    Dim Percorso As String
    Percorso = "|" & Replace(CStr(Nz(rs!percorsoPopup, "")), "&", "") & "|" & _
        Replace(CStr(Nz(rs!Caption, "")), "&", "") & "|"
    VoceRiservata = InStr(1, Percorso, "|Tasto Shift|", vbTextCompare) > 0 Or _
        StrComp(CStr(Nz(rs!TagOriginale, "")), "TastoShift", vbTextCompare) = 0
End Function

' -----------------------------------------------------------------------------
' DBMMenuVerifica  (diagnostica, si lancia dalla finestra Immediata)
'   Prova a risolvere tutte le righe presenti e scrive l'esito di ognuna in
'   <cartella>\DBMMenu_Verifica_AAAAMMGG_hhmmss.txt. Non modifica niente.
'   Esempio:  DBMMenuVerifica   oppure   DBMMenuVerifica "C:\Master\Log"
' -----------------------------------------------------------------------------
Public Sub DBMMenuVerifica(Optional ByVal cartella As String = "")
    Dim db As Object, rs As Object, ctl As Object, fs As Object, log As Object
    Dim Percorso As String, esito As String, n As Long, errori As Long, duplicati As Object
    Dim chiave As String
    On Error GoTo errore
    If Len(cartella) = 0 Then cartella = CurrentProject.path
    Set fs = CreateObject("Scripting.FileSystemObject")
    Percorso = fs.BuildPath(cartella, "DBMMenu_Verifica_" & Format$(Now, "yyyymmdd_hhnnss") & ".txt")
    Set log = fs.CreateTextFile(Percorso, False, True)
    Set db = CurrentDb
    Set duplicati = CreateObject("Scripting.Dictionary")
    duplicati.CompareMode = vbTextCompare
    Set rs = db.OpenRecordset("SELECT * FROM [" & tabella & "] WHERE " & DBMMenuFiltroPresenti() & " ORDER BY ID", 4)
    Do Until rs.EOF
        n = n + 1
        Set ctl = DBMMenuRisolvi(rs, esito)
        If Not ctl Is Nothing Then
            ' Due righe sulla stessa posizione sono un errore di configurazione.
            chiave = CStr(rs!nomeBarra) & "|" & CStr(rs!PercorsoIndici)
            If duplicati.Exists(chiave) Then
                esito = "Righe duplicate sulla stessa posizione."
                Set ctl = Nothing
            Else
                duplicati.Add chiave, True
            End If
        End If
        If ctl Is Nothing Then errori = errori + 1
        log.WriteLine rs!Id & " | " & rs!nomeBarra & " | " & Nz(rs!percorsoPopup, "") & "|" & _
            Nz(rs!Caption, "") & " | " & esito & " | DaGestire=" & Nz(rs!DaGestire, False)
        rs.MoveNext
    Loop
    rs.Close
    log.WriteLine "Voci=" & n & " | Irrisolte=" & errori
    log.Close
    Debug.Print "Verifica menu:", n & " voci", errori & " irrisolte"
    Debug.Print Percorso
    Exit Sub
errore:
    Dim Numero As Long, Descrizione As String
    Numero = Err.Number
    Descrizione = Err.Description
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close
    If Not log Is Nothing Then
        log.WriteLine "ERRORE | " & Numero & " | " & Descrizione
        log.Close
    End If
    On Error GoTo 0
    Err.Raise Numero, "DBMMenuVerifica", Descrizione
End Sub

' -----------------------------------------------------------------------------
' DBMMenuApplicaConfigurazione
'   Ingresso usato dall'editor (maschera DBMGestioneMenu):
'   applica = False -> solo verifica e piano nel log;
'   applica = True  -> applica davvero le modifiche alla barra.
' -----------------------------------------------------------------------------
Public Sub DBMMenuApplicaConfigurazione(Optional ByVal applica As Boolean = False)
    If Not DBMMenuSchemaStruttura() Then Err.Raise 5, , "Installare la gestione strutturale del menu."
    Call DBMMenuApplicaStruttura(applica)
End Sub
