Attribute VB_Name = "modDBMEditorMenu"
Option Compare Database
Option Explicit
' =============================================================================
' modDBMEditorMenu
'
' SCOPO
'   - Apertura dell'editor del menu (maschera DBMGestioneMenu), consentita
'     solo in modalita' manutenzione. E' l'azione della voce di menu
'     "Gestione menu" (Tag DBM_GestioneMenu, voce riservata).
'   - Titolo della finestra di Access e della maschera Inizio: in
'     manutenzione diventano "<programma> - Manutenzione", cosi' si vede
'     subito che il programma e' sbloccato. Il titolo normale viene salvato
'     la prima volta nelle proprieta' DBMAppTitleBase e DBMInizioCaptionBase.
'   - Verifica richiesta dal pulsante "Verifica" dell'editor.
'
' MODULO COMUNE: identico in DBMaster e DBMeeting. Il nome del programma
' viene dalla costante NOME_APPLICATIVO del modulo delle costanti del
' programma (DBMaster: modCostantiApplicativo; DBMeeting: modDBMCostanti).
'
' Solo late binding.
'
' REGISTRO MODIFICHE
'   27/11/2026  Versione DBMeeting.
'   19/12/2026  Portato in DBMaster come modulo comune: commenti, nome del
'               programma da NOME_APPLICATIVO invece che scritto nel codice.
' =============================================================================

' Nome della maschera editor e Tag della voce di menu che la apre.
Public Const DBM_NOME_EDITOR_MENU As String = "DBMGestioneMenu"
Public Const DBM_TAG_EDITOR_MENU As String = "DBM_GestioneMenu"

' -----------------------------------------------------------------------------
' DBMMenuApriGestione  (azione di menu: =DBMMenuApriGestione())
'   Apre l'editor del menu se la manutenzione e' attiva.
' -----------------------------------------------------------------------------
Public Function DBMMenuApriGestione() As Boolean
    On Error GoTo errore
    If Not DBMMenuManutenzioneAttiva() Then
        MsgBox "Attivare la manutenzione da Inizio con sequenza e password.", vbInformation
        Exit Function
    End If
    DoCmd.OpenForm DBM_NOME_EDITOR_MENU, acNormal
    DBMMenuApriGestione = True
    Exit Function
errore:
    MsgBox "Apertura gestione menu interrotta: " & Err.Number & vbCrLf & Err.Description, vbExclamation
End Function

' -----------------------------------------------------------------------------
' DBMMenuAggiornaInizio
'   Aggiorna il titolo di Access (proprieta' AppTitle) e la didascalia della
'   maschera Inizio secondo lo stato della manutenzione.
' -----------------------------------------------------------------------------
Public Sub DBMMenuAggiornaInizio()
    Dim db As Object, frm As Object, attiva As Boolean
    Dim Titolo As String, titoloBase As String
    Set db = CurrentDb
    attiva = DBMMenuManutenzioneAttiva()
    ' Titolo normale: salvato una volta in DBMAppTitleBase.
    titoloBase = DBMLeggiTitoloBase(db, "DBMAppTitleBase", LeggiProprietaTitolo(db, "AppTitle", NOME_APPLICATIVO))
    If attiva Then
        Titolo = NOME_APPLICATIVO & " - Manutenzione"
    Else
        Titolo = titoloBase
    End If
    If StrComp(LeggiProprietaTitolo(db, "AppTitle", ""), Titolo, vbBinaryCompare) <> 0 Then
        ScriviProprietaTitolo db, "AppTitle", Titolo
        Application.RefreshTitleBar
    End If
    If Not CurrentProject.AllForms("Inizio").IsLoaded Then Exit Sub
    Set frm = Forms("Inizio")
    ' 0 = visualizzazione struttura: non si cambia la didascalia.
    If frm.CurrentView = 0 Then Exit Sub
    titoloBase = DBMLeggiTitoloBase(db, "DBMInizioCaptionBase", CStr(frm.Caption))
    If attiva Then
        frm.Caption = NOME_APPLICATIVO & " - Manutenzione"
    Else
        frm.Caption = titoloBase
    End If
End Sub

' Legge il titolo base dalla proprieta' "Nome"; se manca la crea col
' valore predefinito (cosi' il titolo normale non si perde mai).
Private Function DBMLeggiTitoloBase(ByVal db As Object, ByVal Nome As String, ByVal predefinito As String) As String
    Dim valore As String
    valore = LeggiProprietaTitolo(db, Nome, "")
    If Len(valore) = 0 Then
        valore = predefinito
        If Len(valore) = 0 Then valore = NOME_APPLICATIVO
        ScriviProprietaTitolo db, Nome, valore
    End If
    DBMLeggiTitoloBase = valore
End Function

' Legge una proprieta' testo del database (3270 = assente -> predefinito).
Private Function LeggiProprietaTitolo(ByVal db As Object, ByVal Nome As String, ByVal predefinito As String) As String
    On Error GoTo errore
    LeggiProprietaTitolo = CStr(Nz(db.Properties(Nome).Value, predefinito))
    Exit Function
errore:
    If Err.Number <> 3270 Then Err.Raise Err.Number, "LeggiProprietaTitolo", Err.Description
    LeggiProprietaTitolo = predefinito
End Function

' Scrive una proprieta' testo del database, creandola se manca (10 = dbText).
Private Sub ScriviProprietaTitolo(ByVal db As Object, ByVal Nome As String, ByVal valore As String)
    Dim proprieta As Object
    On Error GoTo errore
    db.Properties(Nome).Value = valore
    Exit Sub
errore:
    If Err.Number <> 3270 Then Err.Raise Err.Number, "ScriviProprietaTitolo", Err.Description
    Set proprieta = db.CreateProperty(Nome, 10, valore)
    db.Properties.Append proprieta
End Sub

' -----------------------------------------------------------------------------
' DBMMenuEditorVerifica  (pulsante "Verifica" dell'editor)
'   Con la gestione strutturale installata esegue la verifica completa
'   (piano nel log, nessuna modifica alla barra). La parte dopo l'If e' il
'   vecchio controllo, rimasto solo per database non ancora migrati.
' -----------------------------------------------------------------------------
Public Sub DBMMenuEditorVerifica()
    Dim db As Object, rs As Object, ctl As Object, esito As String
    Dim n As Long, Numero As Long, Descrizione As String
    On Error GoTo errore
    If DBMMenuSchemaStruttura() Then
        Call DBMMenuApplicaStruttura(False)
        Exit Sub
    End If
    If Not DBMMenuManutenzioneAttiva() Then Err.Raise 5, , "Manutenzione non attiva."
    Set db = CurrentDb
    Set rs = db.OpenRecordset("SELECT * FROM TabMenuLegacyConfig WHERE DaGestire=True ORDER BY ID", 4)
    Do Until rs.EOF
        Set ctl = DBMMenuRisolvi(rs, esito)
        If ctl Is Nothing Then Err.Raise 5, , "ID " & rs!Id & ": " & esito
        n = n + 1
        rs.MoveNext
    Loop
    rs.Close
    Call DBMMenuApplicaConfigurazione(False)
    MsgBox "Verifica completata: " & n & " voci gestite risolte." & vbCrLf & _
        "La verifica non applica le modifiche al menu.", vbInformation
    Exit Sub
errore:
    Numero = Err.Number
    Descrizione = Err.Description
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close
    On Error GoTo 0
    Err.Raise Numero, "DBMMenuEditorVerifica", Descrizione
End Sub
