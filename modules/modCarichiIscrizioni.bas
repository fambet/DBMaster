Attribute VB_Name = "modCarichiIscrizioni"
Option Compare Database
Option Explicit

' =============================================================================
' modCarichiIscrizioni (01/01/2027, richiesta di Fabio)
'   Carichi delle iscrizioni CSV (portali FIN e UISP) NEL BACKEND.
'
' PERCHE'
'   Fino al 31/12/2026 le righe dell'ultimo carico stavano nel frontend, nella
'   tabella locale UispIscrizioniCsv: chi riceveva una copia del programma
'   riceveva anche nomi e date di nascita degli atleti. Ora stanno nella
'   tabella CarichiIscrizioni di MeetingDatiFin.mdb / MeetingDatiUisp.mdb,
'   collegata al programma come le altre.
'
' COSA CONTIENE LA TABELLA
'   Una riga per ogni riga del CSV (piu' le variazioni: ritirate, avvisi), con
'   lo Stato (INSERITA, SCARTATA, ...) e il Motivo. Serve SOLO per gli esiti e
'   le segnalazioni: le iscrizioni vere sono in MeetingIscrizioni e Staffette,
'   quindi perdere un carico non fa perdere iscrizioni (basta ricaricare il CSV).
'   Si conserva UN carico per manifestazione: quello nuovo sostituisce il
'   precedente della stessa manifestazione (modImportIscrizioniUISP.DepositaCsv).
'
' QUANDO SI CANCELLA DA SOLA (CarichiPulisciConclusi, a ogni avvio)
'   Dal giorno dopo l'ultimo turno della manifestazione. Un carico fatto OGGI
'   non si tocca mai, anche a manifestazione conclusa: si cancella dal giorno
'   dopo il carico. Le date si rileggono ogni volta da Località e
'   LocalitàTurni: se la manifestazione e' rinviata basta aggiornarle.
'   Si cancella anche insieme alla manifestazione (maschera Località) e con il
'   cambio di stagione.
'
' DOVE VIENE CHIAMATO
'   Utility.AggiornaArchivioSuDisco ........ CarichiCreaStruttura (versione archivio
'                                            DBMEETING_01_01_2027_R1)
'   Nuoto.CollegaTabelle ................... collegamento e CarichiAvvio (avvio,
'                                            cambio archivio o settore)
'   modImportIscrizioniUISP ................ importazione, esiti, ultimo carico
'   Form Località / ImpostaStagione ......... CarichiCancellaOrfani
'
' IN EMERGENZA
'   - per non cancellare piu' niente in automatico: in CarichiAvvio mettere un
'     apice davanti a "CarichiPulisciConclusi";
'   - tutto cio' che viene tolto e' scritto in Log\Registro_AAAAMM.txt.
' =============================================================================

' Nome della tabella, uguale nel backend e nel collegamento. Nelle istruzioni
' SQL di modImportIscrizioniUISP il nome e' scritto per esteso.
Public Const TABELLA_CARICHI As String = "CarichiIscrizioni"

' Vecchia tabella locale del frontend, da svuotare ed eliminare.
Private Const TABELLA_LOCALE_VECCHIA As String = "UispIscrizioniCsv"

' Costanti DAO (late binding: nessun riferimento a librerie).
Private Const FALLISCI_SU_ERRORE As Long = 128      ' dbFailOnError
Private Const SOLA_LETTURA As Long = 4              ' dbOpenSnapshot
Private Const TIPO_TESTO As Long = 10               ' dbText
Private Const TIPO_MEMO As Long = 12                ' dbMemo

' -----------------------------------------------------------------------------
' CarichiCreaStruttura
'   Crea la tabella nell'archivio di gara, se manca. La chiama l'aggiornamento
'   degli archivi (Utility.AggiornaArchivioSuDisco) dentro la sua transazione:
'   se qualcosa non riesce si annulla tutto e la versione resta quella di prima.
'   Rispetto alla vecchia tabella locale mancano FileCsv, RecordCsv (riga
'   originale del CSV, che raddoppiava lo spazio) e NormGruppo: non servono
'   dopo l'importazione.
' -----------------------------------------------------------------------------
Public Sub CarichiCreaStruttura(ByVal db As Object)
    Dim campo As Object
    If Not TrovaTabella(db, TABELLA_CARICHI) Is Nothing Then Exit Sub
    db.Execute "CREATE TABLE [CarichiIscrizioni] (" & _
        "[IdRiga] COUNTER CONSTRAINT [PK_CarichiIscrizioni] PRIMARY KEY, [IdCarico] LONG, [RigaCsv] LONG, " & _
        "[DataCarico] DATETIME, [IdMeeting] LONG, [SettoreCsv] TEXT(4), " & _
        "[CFAtleta] MEMO, [CognomeCsv] MEMO, [NomeCsv] MEMO, [SessoCsv] MEMO, [NascitaCsv] MEMO, " & _
        "[SocietaCsv] MEMO, [CFSocieta] MEMO, [GaraCsv] MEMO, [TempoCsv] MEMO, [CFComponenti] MEMO, " & _
        "[ComponentiCsv] MEMO, [DatiComponentiCsv] MEMO, [RegioneCsv] MEMO, [CodiceIscrizioneCsv] MEMO, " & _
        "[AssenzaCsv] MEMO, [NormSoc] TEXT(16), [NormAtleta] TEXT(16), [NormComponenti] TEXT(67), " & _
        "[NormRegione] TEXT(3), [NormGara] TEXT(7), [NormCategoria] TEXT(4), [NormTipo] TEXT(1), " & _
        "[NormSesso] TEXT(1), [NormData] DATETIME, [NormIdGara] LONG, [NormMin] LONG, [NormSec] LONG, " & _
        "[NormCent] LONG, [NormStaffetta] BYTE, [NormAssenza] YESNO, " & _
        "[FinCartellino] TEXT(10), [FinSessoGara] TEXT(1), [Stato] TEXT(20), [Motivo] MEMO)", FALLISCI_SU_ERRORE
    db.Execute "CREATE INDEX [IX_CarichiRiga] ON [CarichiIscrizioni] ([IdCarico], [RigaCsv])", FALLISCI_SU_ERRORE
    db.Execute "CREATE INDEX [IX_CarichiMeeting] ON [CarichiIscrizioni] ([IdMeeting])", FALLISCI_SU_ERRORE
    db.TableDefs.Refresh
    ' Stringhe vuote ammesse, come nella vecchia tabella di appoggio.
    For Each campo In db.TableDefs(TABELLA_CARICHI).Fields
        If campo.Type = TIPO_TESTO Or campo.Type = TIPO_MEMO Then campo.AllowZeroLength = True
    Next campo
End Sub

' -----------------------------------------------------------------------------
' CarichiAvvio
'   All'avvio e a ogni cambio di archivio: la chiama Nuoto.CollegaTabelle dopo
'   aver aggiornato la struttura e creato il collegamento. Recupera l'eventuale
'   carico rimasto nel frontend e toglie i carichi delle manifestazioni
'   concluse. Nessun messaggio a video: gli errori vanno nel registro e non
'   bloccano l'avvio del programma.  settore: "FIN" o "UISP".
' -----------------------------------------------------------------------------
Public Sub CarichiAvvio(ByVal settore As String)
    If Not CarichiDisponibili() Then Exit Sub
    CarichiRecuperaLocale settore
    CarichiPulisciConclusi
End Sub

' -----------------------------------------------------------------------------
' CarichiRecuperaLocale
'   Passaggio dal vecchio sistema, una volta per postazione: copia nel backend
'   il carico ancora presente nella tabella locale e poi elimina la tabella.
'   - si copiano solo le righe del settore aperto e di manifestazioni che
'     esistono, e solo se nel backend non c'e' ancora nessun carico (altrimenti
'     un'altra postazione ne ha gia' fatto uno piu' recente);
'   - se restano righe dell'altro settore la tabella locale rimane fino a
'     quando si apre il programma in quel settore.
' -----------------------------------------------------------------------------
Private Sub CarichiRecuperaLocale(ByVal settore As String)
    Dim db As Object, area As Object, vecchia As Object, campi As String
    Dim filtro As String, copiate As Long, tolte As Long, transazione As Boolean, Dettaglio As String
    On Error GoTo errore
    Set db = CurrentDb
    ' La vecchia tabella era negli elenchi da svuotare (ResetTabTemp): via anche
    ' da li'. CarichiIscrizioni NON va mai aggiunta a TabelleTemp, perche' il
    ' reset delle tabelle temporanee svuoterebbe il backend di tutte le postazioni.
    If Not TrovaTabella(db, "TabelleTemp") Is Nothing Then
        db.Execute "DELETE FROM [TabelleTemp] WHERE [NomeTabella] IN ('" & TABELLA_LOCALE_VECCHIA & "','" & _
            TABELLA_CARICHI & "')", FALLISCI_SU_ERRORE
    End If
    Set vecchia = TrovaTabella(db, TABELLA_LOCALE_VECCHIA)
    If vecchia Is Nothing Then Exit Sub
    If Len(vecchia.Connect) > 0 Then Exit Sub            ' un collegamento non si tocca
    If TabellaHaCampo(vecchia, "SettoreCsv") Then
        filtro = " WHERE Nz([SettoreCsv],'UISP')='" & settore & "'"
    Else
        filtro = " WHERE '" & settore & "'='UISP'"   ' versioni senza FIN: solo carichi UISP
    End If
    campi = CampiComuni(vecchia, db.TableDefs(TABELLA_CARICHI))
    Set vecchia = Nothing

    Set area = DBEngine.Workspaces(0)
    area.BeginTrans
    transazione = True
    If DCount("*", TABELLA_CARICHI) = 0 Then
        db.Execute "INSERT INTO [" & TABELLA_CARICHI & "] (" & campi & ") SELECT " & campi & _
            " FROM [" & TABELLA_LOCALE_VECCHIA & "]" & filtro & _
            " AND [IdMeeting] IN (SELECT [IdLocalità] FROM [Località]) ORDER BY [IdRiga]", FALLISCI_SU_ERRORE
        copiate = db.RecordsAffected
    End If
    db.Execute "DELETE FROM [" & TABELLA_LOCALE_VECCHIA & "]" & filtro, FALLISCI_SU_ERRORE
    tolte = db.RecordsAffected
    area.CommitTrans
    transazione = False
    If tolte > 0 Then RegistraEvento "modCarichiIscrizioni.CarichiRecuperaLocale", _
        "Carico locale: righe copiate nel backend " & copiate & ", tolte dal frontend " & tolte
    If DCount("*", TABELLA_LOCALE_VECCHIA) = 0 Then
        db.Execute "DROP TABLE [" & TABELLA_LOCALE_VECCHIA & "]", FALLISCI_SU_ERRORE
        db.TableDefs.Refresh
        RegistraEvento "modCarichiIscrizioni.CarichiRecuperaLocale", "Tabella locale eliminata: " & TABELLA_LOCALE_VECCHIA
    End If
    Exit Sub
errore:
    Dettaglio = "Errore " & Err.Number & ": " & Err.Description
    On Error Resume Next
    If transazione Then area.Rollback
    RegistraEvento "modCarichiIscrizioni.CarichiRecuperaLocale", Dettaglio
End Sub

' -----------------------------------------------------------------------------
' CarichiPulisciConclusi
'   Toglie i carichi delle manifestazioni concluse (vedi ManifestazioneConclusa)
'   e quelli di manifestazioni che non esistono piu'. Per ogni manifestazione
'   valgono DUE condizioni insieme: ultimo turno prima di oggi E ultimo carico
'   prima di oggi.
'   Orologio del PC sbagliato in avanti: al peggio si perde l'elenco degli
'   esiti, che torna ricaricando il CSV; le iscrizioni non si toccano.
' -----------------------------------------------------------------------------
Private Sub CarichiPulisciConclusi()
    Dim db As Object, rs As Object, daTogliere As Collection, idMeeting As Variant
    On Error GoTo errore
    CarichiCancellaOrfani
    Set db = CurrentDb
    ' Postazione di prechiamata: Località e' in rete ma i turni sono quelli
    ' dell'archivio locale, quindi le date non sono affidabili. La pulizia la
    ' fa la postazione principale.
    If StrComp(db.TableDefs("Località").Connect, db.TableDefs("LocalitàTurni").Connect, vbTextCompare) <> 0 Then Exit Sub
    Set daTogliere = New Collection
    Set rs = db.OpenRecordset("SELECT [IdMeeting],Max([DataCarico]) AS [UltimoCarico]" & _
        " FROM [CarichiIscrizioni] WHERE [IdMeeting] Is Not Null GROUP BY [IdMeeting]", SOLA_LETTURA)
    Do Until rs.EOF
        If Not IsNull(rs!UltimoCarico.Value) Then
            If DateValue(rs!UltimoCarico.Value) < Date Then
                If ManifestazioneConclusa(db, CLng(rs!idMeeting.Value)) Then daTogliere.Add CLng(rs!idMeeting.Value)
            End If
        End If
        rs.MoveNext
    Loop
    rs.Close
    For Each idMeeting In daTogliere
        db.Execute "DELETE FROM [CarichiIscrizioni] WHERE [IdMeeting]=" & idMeeting, FALLISCI_SU_ERRORE
        RegistraEvento "modCarichiIscrizioni.CarichiPulisciConclusi", "Manifestazione " & idMeeting & _
            " conclusa: tolte " & db.RecordsAffected & " righe di carico"
    Next idMeeting
    Exit Sub
errore:
    RegistraEvento "modCarichiIscrizioni.CarichiPulisciConclusi", "Errore " & Err.Number & ": " & Err.Description
End Sub

' True se l'ultimo giorno di gara e' passato. Nel dubbio risponde False (non si
' cancella): data della manifestazione mancante, un turno senza data, oppure
' gare in un turno successivo al primo che non e' descritto in LocalitàTurni.
Private Function ManifestazioneConclusa(ByVal db As Object, ByVal idMeeting As Long) As Boolean
    Dim rs As Object, ultimoTurno As Long
    Set rs = db.OpenRecordset("SELECT [DataManifestazione] FROM [Località]" & _
        " WHERE [IdLocalità]=" & idMeeting, SOLA_LETTURA)
    If rs.EOF Then Exit Function
    If IsNull(rs!DataManifestazione.Value) Then Exit Function
    If DateValue(rs!DataManifestazione.Value) >= Date Then Exit Function
    rs.Close
    ultimoTurno = 1         ' senza turni descritti vale la data della manifestazione
    Set rs = db.OpenRecordset("SELECT [Turno],[DataI] FROM [LocalitàTurni] WHERE [IdLocalità]=" & idMeeting, SOLA_LETTURA)
    Do Until rs.EOF
        If IsNull(rs!DataI.Value) Then Exit Function
        If DateValue(rs!DataI.Value) >= Date Then Exit Function
        If Nz(rs!Turno.Value, 0) > ultimoTurno Then ultimoTurno = rs!Turno.Value
        rs.MoveNext
    Loop
    rs.Close
    ManifestazioneConclusa = (Nz(DMax("[Turno]", "GareLocalità", "[IdLocalità]=" & idMeeting), 1) <= ultimoTurno)
End Function

' -----------------------------------------------------------------------------
' CarichiCancellaOrfani
'   Toglie i carichi delle manifestazioni che non sono piu' in Località. La
'   chiamano la maschera Località dopo una cancellazione, il cambio di stagione
'   (prima della compattazione del backend) e la pulizia all'avvio.
' -----------------------------------------------------------------------------
Public Sub CarichiCancellaOrfani()
    Dim db As Object
    On Error GoTo errore
    If Not CarichiDisponibili() Then Exit Sub
    Set db = CurrentDb
    db.Execute "DELETE FROM [CarichiIscrizioni] WHERE [IdMeeting] Is Null" & _
        " OR [IdMeeting] NOT IN (SELECT [IdLocalità] FROM [Località])", FALLISCI_SU_ERRORE
    If db.RecordsAffected > 0 Then RegistraEvento "modCarichiIscrizioni.CarichiCancellaOrfani", _
        "Tolte " & db.RecordsAffected & " righe di carico di manifestazioni cancellate"
    Exit Sub
errore:
    RegistraEvento "modCarichiIscrizioni.CarichiCancellaOrfani", "Errore " & Err.Number & ": " & Err.Description
End Sub

' True se la tabella dei carichi e' collegata.
Public Function CarichiDisponibili() As Boolean
    Dim db As Object, td As Object
    Set db = CurrentDb      ' tenere CurrentDb in una variabile: senza, td darebbe errore 3420
    Set td = TrovaTabella(db, TABELLA_CARICHI)
    If Not td Is Nothing Then CarichiDisponibili = (Len(td.Connect) > 0)
End Function

' Controllo prima dell'importazione: la tabella deve stare nello stesso archivio
' delle iscrizioni, altrimenti la transazione non le terrebbe insieme.
Public Sub CarichiVerificaCollegamento(ByVal db As Object)
    If Not CarichiDisponibili() Then _
        Err.Raise 5, , "Tabella dei carichi non collegata: chiudere e riaprire DBMaster."
    If StrComp(db.TableDefs(TABELLA_CARICHI).Connect, db.TableDefs("MeetingAtleti").Connect, vbTextCompare) <> 0 Then _
        Err.Raise 5, , "La tabella dei carichi non e' nello stesso archivio delle iscrizioni: riaprire DBMaster."
End Sub

' Tabella o collegamento con quel nome, Nothing se non c'e'.
Private Function TrovaTabella(ByVal db As Object, ByVal Nome As String) As Object
    Dim td As Object
    For Each td In db.TableDefs
        If StrComp(td.Name, Nome, vbTextCompare) = 0 Then
            Set TrovaTabella = td
            Exit Function
        End If
    Next td
End Function

Private Function TabellaHaCampo(ByVal td As Object, ByVal Nome As String) As Boolean
    Dim campo As Object
    For Each campo In td.Fields
        If StrComp(campo.Name, Nome, vbTextCompare) = 0 Then
            TabellaHaCampo = True
            Exit Function
        End If
    Next campo
End Function

' Elenco "[a],[b],..." dei campi presenti in tutte e due le tabelle.
Private Function CampiComuni(ByVal origine As Object, ByVal destinazione As Object) As String
    Dim campo As Object, elenco As String
    For Each campo In destinazione.Fields
        If TabellaHaCampo(origine, campo.Name) Then elenco = elenco & ",[" & campo.Name & "]"
    Next campo
    CampiComuni = mID$(elenco, 2)
End Function
