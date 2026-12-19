Attribute VB_Name = "modImportIscrizioniUISP"
Option Compare Database
Option Explicit

Private Const ERRORE_RIGA As Long = vbObjectError + 871
Private Const azione As Long = 128 ' dbFailOnError
Private Const ISTANTANEA As Long = 4 ' dbOpenSnapshot
Private Const DINAMICO As Long = 2 ' dbOpenDynaset
Private Const FORM_ESITO_UISP As String = "frmUispEsitoImportazione"
Private Const TABELLA_CARICHI As String = "UispIscrizioniCsv"

Private caricoEsitoUisp As Long
Private testoEsitoUisp As String
Private esitoUispDaConfermare As Boolean
Private esitoUispSoloScarti As Boolean
Private esitoUispConfermato As Boolean
Private esitoUispPronto As Boolean

Public Function IscrizioniUispNuovoCsv(ByVal Percorso As String) As Boolean
    Dim csv As String, pos As Long, Intestazione As Collection
    If LCase$(Right$(Percorso, 4)) <> ".csv" Then Exit Function
    csv = LeggiUtf8(Percorso)
    pos = 1
    Set Intestazione = LeggiRecord(csv, pos)
    ' Anche un'intestazione incompleta del nuovo formato entra nella validazione UISP.
    IscrizioniUispNuovoCsv = contiene(Intestazione, "Codice fiscale della società") _
        Or contiene(Intestazione, "Codici fiscali dei componenti") _
        Or contiene(Intestazione, IntestazioneComponentiUisp()) _
        Or contiene(Intestazione, "Codice dell'iscrizione") _
        Or contiene(Intestazione, "Assenza dichiarata")
End Function

Public Sub ImportaCsvIscrizioniUisp(ByVal Percorso As String, ByVal idMeeting As Long, _
    ByVal Turno As Long, ByVal modo As Long)
    ImportaCsvIscrizioni Percorso, idMeeting, Turno, modo, "UISP"
End Sub

Public Sub ImportaCsvIscrizioniFin(ByVal Percorso As String, ByVal idMeeting As Long, _
    ByVal Turno As Long, ByVal modo As Long)
    ImportaCsvIscrizioni Percorso, idMeeting, Turno, modo, "FIN"
End Sub

Private Sub ImportaCsvIscrizioni(ByVal Percorso As String, ByVal idMeeting As Long, _
    ByVal Turno As Long, ByVal modo As Long, ByVal settore As String)

    Dim db As Object, ws As Object, rs As Object, meeting As Object
    Dim Societa As Object, atleti As Object, gare As Object, iscrizioni As Object
    Dim societaScritte As Object, atletiScritti As Object
    Dim regioni As Object, distanze As Object, classi As Object, codCategorie As Object
    Dim tipiCsv As Object, tipiIndividuali As Object
    Dim carico As Long, filtro As String, annoMeeting As Long, transazione As Boolean
    Dim riga As Long, nota As String, esito As Long, Messaggio As String
    Dim nGare As Long, nStaff As Long, nInd As Long, nRel As Long, nScarti As Long
    Dim k As Variant, a As Variant, s As Variant
    Dim statiGare As Object, avvisiSerie As Object, individualiCsv As Object
    Dim atletiRitiroCsv As Object, notaRitiriCsv As String
    Dim staffCsv As Object, gruppiStaffCsv As Object, gruppiSospesi As Object
    Dim programma As String, motivoVariazione As String, limiteStaff As Long
    Dim chiave As String, fase As String, rigaNormalizzazione As Long
    Dim indiciFin As Object, tutteGare As Object, fin As Boolean, nEscluse As Long
    On Error GoTo errore
    fin = (settore = "FIN")
    If StrComp(Nz(Forms!inizio!Comitato, ""), settore, vbTextCompare) <> 0 Then _
        Err.Raise 5, , "La procedura richiede il settore " & settore & "."
    If idMeeting <= 0 Or modo < 1 Or modo > 3 Then Err.Raise 5, , "Manifestazione o modalità non valida."
    If Not EsisteMascheraEsitoUisp() Then _
        Err.Raise 5, , "La maschera esiti del carico deve essere installata nel front-end."
    DoCmd.Hourglass True
    Set db = CurrentDb
    Set ws = DBEngine.Workspaces(0)
    fase = "Deposito CSV"
    CreaAppoggio db
    carico = DepositaCsv(db, ws, Percorso, idMeeting, settore, indiciFin)
    filtro = "[IdCarico]=" & carico
    fase = "Lettura manifestazione"
    Set meeting = db.OpenRecordset("SELECT * FROM [Località] WHERE [IdLocalità]=" & idMeeting, DINAMICO)
    If meeting.EOF Then Err.Raise 5, , "Manifestazione assente da Località."
    If IsNull(meeting!DataManifestazione) Then Err.Raise 5, , "Data manifestazione mancante."
    annoMeeting = Year(meeting!DataManifestazione)
    meeting.Close
    Set Societa = Dizionario()
    Set atleti = Dizionario()
    Set iscrizioni = Dizionario()
    fase = "Lettura Regioni"
    Set regioni = LeggiRegioni(db)
    fase = "Lettura Distanze"
    If fin Then
        Set distanze = LeggiDistanzeFin(db)
    Else
        Set distanze = LeggiDistanze(db)
    End If
    fase = "Lettura Categorie"
    Set classi = LeggiCategorie(db)
    Set codCategorie = Dizionario()
    Set tipiCsv = Dizionario()
    fase = "Lettura DescCategorie"
    LeggiCodCategorie db, codCategorie, tipiCsv
    fase = "Lettura programma gare"
    Set gare = CaricaGare(db, idMeeting, Turno)
    Set rs = db.OpenRecordset("SELECT * FROM [UispIscrizioniCsv] WHERE " & filtro & " ORDER BY [RigaCsv]", DINAMICO)

    If fin Then
        If Turno > 0 Then Set tutteGare = CaricaGare(db, idMeeting, 0)
        fase = "Normalizzazione individuali FIN"
        NormalizzaPassataFin rs, False, indiciFin, Societa, atleti, regioni, distanze, _
            classi, codCategorie, gare, tutteGare, iscrizioni, annoMeeting, rigaNormalizzazione
        fase = "Normalizzazione staffette FIN"
        NormalizzaPassataFin rs, True, indiciFin, Societa, atleti, regioni, distanze, _
            classi, codCategorie, gare, tutteGare, iscrizioni, annoMeeting, rigaNormalizzazione
    Else
        ' Prima le individuali: le relative anagrafiche servono anche alle staffette.
        fase = "Lettura tipi atleta dal CSV"
        Set tipiIndividuali = LeggiTipiIndividuali(rs, tipiCsv)
        fase = "Normalizzazione individuali"
        NormalizzaPassata db, rs, False, Societa, atleti, _
            regioni, distanze, classi, codCategorie, gare, iscrizioni, tipiCsv, tipiIndividuali, rigaNormalizzazione
        fase = "Normalizzazione staffette"
        NormalizzaPassata db, rs, True, Societa, atleti, _
            regioni, distanze, classi, codCategorie, gare, iscrizioni, tipiCsv, tipiIndividuali, rigaNormalizzazione
    End If
    fase = "Riepilogo anteprima"
    rs.Close
    Set rs = db.OpenRecordset("SELECT [Stato],[NormStaffetta] FROM [UispIscrizioniCsv] WHERE " & filtro, ISTANTANEA)
    Do While Not rs.EOF
        Select Case rs!stato
            Case "SCARTATA": nScarti = nScarti + 1
            Case "ESCLUSA": nEscluse = nEscluse + 1
            Case "PRONTA"
                If IsNull(rs!NormStaffetta) Then
                    nInd = nInd + 1
                Else
                    nRel = nRel + 1
                End If
        End Select
        rs.MoveNext
    Loop
    rs.Close
    DoCmd.Hourglass False
    Messaggio = "Carico " & settore & " " & carico & " - Manifestazione " & idMeeting & vbCrLf _
        & "Individuali pronte: " & nInd & "   Staffette pronte: " & nRel & "   Scarti: " & nScarti
    If nEscluse > 0 Then Messaggio = Messaggio & vbCrLf & "Escluse per turno: " & nEscluse
    If nInd + nRel = 0 Or (modo = 3 And nScarti > 0) Then
        If modo = 3 And nScarti > 0 Then
            Messaggio = Messaggio & vbCrLf & "Sostituzione sospesa per la presenza di scarti."
        Else
            Messaggio = Messaggio & vbCrLf & "Nessuna iscrizione pronta da scrivere."
        End If
        Call MostraEsitoImportazioneUisp(carico, Messaggio, False, (nScarti > 0))
        Exit Sub
    End If
    If nRel > 0 And modo <> 1 Then
        If Not LeggiLimiteStaffUisp(limiteStaff, settore) Then Exit Sub
    End If
    If modo = 3 Then
        Messaggio = Messaggio & vbCrLf & "CSV completo. Ritira le iscrizioni di provenienza CSV mancanti nel perimetro selezionato."
        If nInd = 0 Then Messaggio = Messaggio & vbCrLf & "Nessuna individuale nel perimetro del file. Saranno ritirate quelle importate modificabili."
        If nRel = 0 Then Messaggio = Messaggio & vbCrLf & "Nessuna staffetta nel perimetro del file. Saranno ritirate quelle importate modificabili."
    End If
    If modo = 2 Then
        Messaggio = Messaggio & vbCrLf & "Per gli atleti con individuali valide nel carico, il CSV " & _
            "sostituisce le loro gare online nel turno selezionato. Le gare mancanti vengono ritirate."
    End If
    If Not MostraEsitoImportazioneUisp(carico, Messaggio, True, (nScarti > 0)) Then Exit Sub

    DoCmd.Hourglass True
    fase = "Scrittura nel backend"
    ws.BeginTrans
    transazione = True
    ' Il record della manifestazione serializza la prenotazione dei progressivi.
    Set meeting = db.OpenRecordset("SELECT * FROM [Località] WHERE [IdLocalità]=" & idMeeting, DINAMICO)
    If meeting.EOF Then Err.Raise 5, , "Manifestazione non più disponibile."
    meeting.LockEdits = True
    meeting.Edit
    nGare = Nz(meeting!ProgressivoGare, 0)
    nStaff = Nz(meeting!ProgressivoStaffette, 0)
    nGare = UltimoProgressivo(db, "MeetingIscrizioni", idMeeting, nGare)
    nStaff = UltimoProgressivo(db, "Staffette", idMeeting, nStaff)
    programma = "SELECT G.[IdGaraLocalità]" & FiltroProgramma(idMeeting, Turno)
    Set statiGare = LeggiStatoGareUisp(db, programma)
    Set avvisiSerie = Dizionario()
    Set individualiCsv = Dizionario()
    Set staffCsv = Dizionario()
    Set gruppiStaffCsv = Dizionario()
    Set gruppiSospesi = Dizionario()
    Set societaScritte = Dizionario()
    Set atletiScritti = Dizionario()
    Set rs = db.OpenRecordset("SELECT * FROM [UispIscrizioniCsv] WHERE " & filtro & _
        " ORDER BY [RigaCsv]", DINAMICO)
    LeggiChiaviCsvUisp rs, individualiCsv, staffCsv, gruppiStaffCsv
    ' Si aggiornano solo anagrafiche richiamate da righe valide.
    Do While Not rs.EOF
        riga = rs!RigaCsv
        If rs!stato = "PRONTA" Then
            chiave = CStr(rs!NormSoc.Value)
            If Not societaScritte.Exists(chiave) Then
                s = Societa(chiave)
                SalvaSocieta db, chiave, s, fin
                societaScritte.Add chiave, True
            End If
        End If
        rs.MoveNext
    Loop
    rs.MoveFirst
    Do While Not rs.EOF
        riga = rs!RigaCsv
        If rs!stato = "PRONTA" And IsNull(rs!NormStaffetta) Then
            chiave = CStr(rs!NormAtleta.Value)
            If Not atletiScritti.Exists(chiave) Then
                a = atleti(chiave)
                SalvaAtleta db, chiave, a, fin
                atletiScritti.Add chiave, True
            End If
        End If
        rs.MoveNext
    Loop
    rs.MoveFirst
    Do While Not rs.EOF
        riga = rs!RigaCsv
        If rs!stato = "PRONTA" And IsNull(rs!NormStaffetta) Then
            motivoVariazione = ""
            If StatoGaraUisp(statiGare, CLng(rs!NormIdGara.Value)) <> 2 Then _
                AccodaIscritto db, idMeeting, CStr(rs!NormAtleta.Value)
            nota = SalvaIndividuale(db, rs, idMeeting, modo, nGare, statiGare, avvisiSerie, motivoVariazione, fin)
            rs.Edit
            rs!stato = nota
            If Len(motivoVariazione) > 0 Then rs!motivo = motivoVariazione
            rs.Update
        End If
        rs.MoveNext
    Loop
    rs.MoveFirst
    Do While Not rs.EOF
        If rs!stato = "PRONTA" And Not IsNull(rs!NormStaffetta) Then
            riga = rs!RigaCsv
            chiave = GruppoStaffCsvUisp(rs)
            motivoVariazione = ""
            nota = SalvaStaffetta(db, rs, idMeeting, annoMeeting, modo, nStaff, atleti, limiteStaff, _
                staffCsv, CLng(gruppiStaffCsv(chiave)), statiGare, avvisiSerie, motivoVariazione, fin)
            If nota = "DA VERIFICARE" Then gruppiSospesi(chiave) = True
            rs.Edit
            rs!stato = nota
            If Len(motivoVariazione) > 0 Then rs!motivo = motivoVariazione
            rs.Update
        End If
        rs.MoveNext
    Loop
    rs.Close
    If modo = 3 Then
        RitiraAssentiUisp db, idMeeting, carico, programma, "MeetingIscrizioni", individualiCsv, _
            gruppiSospesi, statiGare, avvisiSerie, settore
        RitiraAssentiUisp db, idMeeting, carico, programma, "Staffette", staffCsv, _
            gruppiSospesi, statiGare, avvisiSerie, settore
    End If
    If modo = 2 And nInd > 0 Then
        fase = "Ritiro gare individuali per atleta"
        Set atletiRitiroCsv = AtletiPerRitiroAggiornamentoCsv(db, carico, fin, indiciFin, distanze, notaRitiriCsv)
        If atletiRitiroCsv.Count > 0 Then
            RitiraAssentiUisp db, idMeeting, carico, programma, "MeetingIscrizioni", individualiCsv, _
                gruppiSospesi, statiGare, avvisiSerie, settore, atletiRitiroCsv
        End If
    End If
    For Each k In avvisiSerie.Keys
        RegistraVariazioneUisp db, carico, idMeeting, CLng(k), "AVVISO SERIE", _
            "Serie già generate. Valutare la rigenerazione dopo " & avvisiSerie(k) & " variazioni.", settore
    Next k
    meeting!ProgressivoGare = nGare
    meeting!ProgressivoStaffette = nStaff
    meeting.Update
    meeting.Close
    ws.CommitTrans
    transazione = False
    DoCmd.Hourglass False
    fase = "Esito finale"
    Messaggio = "Carico " & settore & " " & carico & " completato." & vbCrLf & RiepilogoRigheUisp(carico)
    If Len(notaRitiriCsv) > 0 Then Messaggio = Messaggio & vbCrLf & notaRitiriCsv
    Call MostraEsitoImportazioneUisp(carico, Messaggio, False, (ContaSegnalazioniUisp(carico) > 0))
    Exit Sub
errore:
    esito = Err.Number
    nota = Err.Description
    On Error Resume Next
    If transazione Then ws.Rollback
    DoCmd.Hourglass False
    If fase = "Esito finale" Then
        Messaggio = "Carico " & settore & " " & carico & " scritto nel backend." & vbCrLf _
            & "Riepilogo non disponibile (" & esito & "). " & nota
    Else
        Messaggio = "Importazione " & settore & " interrotta (" & esito & "). " & nota & vbCrLf _
            & "Carico: " & carico & vbCrLf & "Fase: " & fase
    End If
    If Left$(fase, 15) = "Normalizzazione" And rigaNormalizzazione > 0 Then _
        Messaggio = Messaggio & vbCrLf & "Riga CSV: " & rigaNormalizzazione
    If riga > 0 Then Messaggio = Messaggio & vbCrLf & "Ultima riga in scrittura: " & riga
    If EsisteMascheraEsitoUisp() Then
        Call MostraEsitoImportazioneUisp(carico, Messaggio, False, False)
    Else
        MsgBox Messaggio, vbExclamation, "Importazione " & settore
    End If
End Sub

Private Sub CreaAppoggio(ByVal db As Object)
    Dim t As Object
    For Each t In db.TableDefs
        If StrComp(t.Name, "UispIscrizioniCsv", vbTextCompare) = 0 Then
            If Len(t.Connect) > 0 Then Err.Raise 5, , "La tabella di appoggio del carico deve essere locale."
            CompletaAppoggioUisp db, t
            CompletaAppoggioFin db, t
            Exit Sub
        End If
    Next t
    db.Execute "CREATE TABLE [UispIscrizioniCsv] (" & _
        "[IdRiga] COUNTER CONSTRAINT [PK_UispIscrizioniCsv] PRIMARY KEY, [IdCarico] LONG, [RigaCsv] LONG, " & _
        "[DataCarico] DATETIME, [IdMeeting] LONG, [FileCsv] MEMO, [RecordCsv] MEMO, " & _
        "[CFAtleta] MEMO, [CognomeCsv] MEMO, [NomeCsv] MEMO, [SessoCsv] MEMO, [NascitaCsv] MEMO, " & _
        "[SocietaCsv] MEMO, [CFSocieta] MEMO, [GaraCsv] MEMO, [TempoCsv] MEMO, [CFComponenti] MEMO, " & _
        "[ComponentiCsv] MEMO, [RegioneCsv] MEMO, [NormSoc] TEXT(16), [NormAtleta] TEXT(16), " & _
        "[NormComponenti] TEXT(67), [NormRegione] TEXT(3), [NormGara] TEXT(7), [NormCategoria] TEXT(4), " & _
        "[NormTipo] TEXT(1), [NormSesso] TEXT(1), [NormData] DATETIME, [NormIdGara] LONG, " & _
        "[NormMin] INTEGER, [NormSec] INTEGER, [NormCent] INTEGER, [NormStaffetta] BYTE, " & _
        "[Stato] TEXT(20), [Motivo] MEMO, [DatiComponentiCsv] MEMO, [CodiceIscrizioneCsv] MEMO, [AssenzaCsv] MEMO, [NormAssenza] YESNO)", azione
    CompletaAppoggioFin db, db.TableDefs(TABELLA_CARICHI)
    db.Execute "CREATE INDEX [IX_UispCarico] ON [UispIscrizioniCsv] ([IdCarico], [RigaCsv])", azione
End Sub

Private Sub CompletaAppoggioUisp(ByVal db As Object, ByVal t As Object)
    Dim campo As Variant
    For Each campo In Array("DatiComponentiCsv", "CodiceIscrizioneCsv", "AssenzaCsv")
        If Not CampoPresenteScambio(t, CStr(campo)) Then _
            db.Execute "ALTER TABLE [UispIscrizioniCsv] ADD COLUMN [" & campo & "] MEMO", azione
    Next campo
    If Not CampoPresenteScambio(t, "NormAssenza") Then _
        db.Execute "ALTER TABLE [UispIscrizioniCsv] ADD COLUMN [NormAssenza] YESNO", azione
End Sub

Private Function IntestazioneComponentiUisp() As String
    IntestazioneComponentiUisp = "Componenti con i dati (codice fiscale - tipo atleta - sesso - data di nascita)"
End Function

Private Sub CompletaAppoggioFin(ByVal db As Object, ByVal tabella As Object)
    Dim f As Object, Nome As Variant, Descrizione As Variant
    Set f = Dizionario()
    For Each Nome In tabella.Fields
        f(Nome.Name) = True
    Next Nome
    For Each Descrizione In Array(Array("SettoreCsv", "TEXT(4)"), _
        Array("FinCartellino", "TEXT(10)"), Array("FinSessoGara", "TEXT(1)"), _
        Array("AssenzaCsv", "MEMO"), Array("NormAssenza", "YESNO"))
        If Not f.Exists(Descrizione(0)) Then _
            db.Execute "ALTER TABLE [UispIscrizioniCsv] ADD COLUMN [" & Descrizione(0) & "] " & Descrizione(1), azione
    Next Descrizione
End Sub

Private Function DepositaCsv(ByVal db As Object, ByVal ws As Object, _
    ByVal Percorso As String, ByVal idMeeting As Long, ByVal settore As String, _
    ByRef indiciFin As Object) As Long
    Dim csv As String, pos As Long, inizio As Long, riga As Long, i As Long
    Dim Intestazione As Collection, valori As Collection, campo As Variant, nomi As Variant
    Dim destinazioni As Variant, indici(0 To 14) As Long, rs As Object, carico As Long
    Dim tx As Boolean, errNum As Long, errText As String, dataCarico As Date
    On Error GoTo errore
    csv = LeggiUtf8(Percorso)
    pos = 1
    Set Intestazione = LeggiRecord(csv, pos)
    If settore = "FIN" Then
        Set indiciFin = IndiciCsvFin(Intestazione)
    Else
        nomi = Array("Codice fiscale", "Cognome", "Nome", "Sesso", "Data di nascita", "Società", _
            "Codice fiscale della società", "Gara", "Tempo d'iscrizione", _
            "Codici fiscali dei componenti", "Componenti", "Regione", IntestazioneComponentiUisp(), _
            "Codice dell'iscrizione", "Assenza dichiarata")
        destinazioni = Array("CFAtleta", "CognomeCsv", "NomeCsv", "SessoCsv", "NascitaCsv", "SocietaCsv", _
            "CFSocieta", "GaraCsv", "TempoCsv", "CFComponenti", "ComponentiCsv", "RegioneCsv", _
            "DatiComponentiCsv", "CodiceIscrizioneCsv", "AssenzaCsv")
        For i = LBound(nomi) To UBound(nomi)
            indici(i) = IndiceCampo(Intestazione, CStr(nomi(i)))
            If indici(i) = 0 And i < 12 And i <> 9 Then Err.Raise 5, , "Intestazione CSV mancante: " & nomi(i)
        Next i
        If indici(9) = 0 And indici(12) = 0 Then _
            Err.Raise 5, , "Intestazione CSV mancante per i dati dei componenti."
        If indici(12) > 0 Or indici(13) > 0 Or indici(14) > 0 Then
            For i = 12 To 14
                If indici(i) = 0 Then Err.Raise 5, , "Intestazione CSV mancante: " & nomi(i)
            Next i
        End If
    End If
    dataCarico = Now
    ws.BeginTrans
    tx = True
    ' rev. 19/12/2026 (richiesta Fabio): si conserva SOLO l'ultimo carico.
    ' L'analisi degli scarti e l'esito servono subito dopo l'importazione;
    ' tenere tutti i carichi faceva crescere il front-end di molti MB
    ' (campo Memo RecordCsv con la riga originale). Lo svuotamento e' nella
    ' stessa transazione del nuovo deposito: se il deposito fallisce
    ' (Rollback) il carico precedente resta intatto.
    ' Nota: i ritiri da "aggiornamento CSV" leggono solo il carico corrente,
    ' quindi i carichi precedenti non servono. Lo spazio liberato si
    ' recupera con "Compatta e ripristina".
    db.Execute "DELETE FROM [" & TABELLA_CARICHI & "]", azione
    Set rs = db.OpenRecordset("UispIscrizioniCsv", DINAMICO)
    riga = 1
    Do While pos <= Len(csv)
        inizio = pos
        riga = riga + 1
        Set valori = LeggiRecord(csv, pos)
        If valori.Count <> 1 Or Len(Trim$(valori(1))) > 0 Then
            If valori.Count <> Intestazione.Count Then Err.Raise 5, , "Numero di colonne errato nel record " & riga & "."
            rs.AddNew
            rs!RigaCsv = riga
            rs!dataCarico = dataCarico
            rs!idMeeting = idMeeting
            rs!FileCsv = Percorso
            rs!RecordCsv = mID$(csv, inizio, pos - inizio)
            rs!stato = "GREZZA"
            rs!NormStaffetta = Null
            rs!SettoreCsv = settore
            If settore = "FIN" Then
                If Len(ValoreFin(valori, indiciFin, "Codice_Gara")) > 0 Then _
                    rs!garaCsv = ValoreFin(valori, indiciFin, "Codice_Gara")
                ' rev. 19/12/2026: nominativo, società e componenti in chiaro, solo
                ' per l'elenco degli scarti (la normalizzazione FIN non li usa:
                ' rilegge sempre la riga originale da RecordCsv).
                DatiLeggibiliFin rs, valori, indiciFin
            Else
                For i = LBound(nomi) To UBound(nomi)
                    If indici(i) > 0 Then
                        If Len(valori(indici(i))) > 0 Then rs.Fields(destinazioni(i)).Value = valori(indici(i))
                    End If
                Next i
                ' Null identifica il tracciato precedente, che non aggiorna le assenze.
                If indici(14) > 0 Then
                    If Len(Trim$(valori(indici(14)))) = 0 Then
                        rs!AssenzaCsv = "0"
                    Else
                        rs!AssenzaCsv = valori(indici(14))
                    End If
                End If
            End If
            If carico > 0 Then rs!IdCarico = carico
            rs.Update
            If carico = 0 Then
                rs.Bookmark = rs.LastModified
                carico = rs!idRiga
                rs.Edit
                rs!IdCarico = carico
                rs.Update
            End If
        End If
    Loop
    If carico = 0 Then Err.Raise 5, , "Il CSV non contiene iscrizioni."
    rs.Close
    ws.CommitTrans
    tx = False
    DepositaCsv = carico
    Exit Function
errore:
    errNum = Err.Number
    errText = Err.Description
    On Error Resume Next
    If tx Then ws.Rollback
    If Not rs Is Nothing Then rs.Close
    On Error GoTo 0
    Err.Raise errNum, , errText
End Function

Private Function LeggiUtf8(ByVal Percorso As String) As String
    Dim stream As Object, testo As String
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 2
    stream.Charset = "utf-8"
    stream.Open
    stream.LoadFromFile Percorso
    testo = stream.ReadText
    stream.Close
    If Left$(testo, 1) = ChrW(&HFEFF) Then testo = mID$(testo, 2)
    LeggiUtf8 = testo
End Function

Private Function LeggiRecord(ByVal csv As String, ByRef pos As Long) As Collection
    Dim valori As New Collection, campo As String, c As String
    Dim virgolette As Boolean, chiuso As Boolean
    Do While pos <= Len(csv)
        c = mID$(csv, pos, 1)
        pos = pos + 1
        If virgolette Then
            If c <> """" Then
                campo = campo & c
            ElseIf mID$(csv, pos, 1) = """" Then
                campo = campo & c
                pos = pos + 1
            Else
                virgolette = False
                chiuso = True
            End If
        Else
            Select Case c
                Case ";"
                    valori.Add campo
                    campo = ""
                    chiuso = False
                Case vbCr, vbLf
                    If c = vbCr And mID$(csv, pos, 1) = vbLf Then pos = pos + 1
                    valori.Add campo
                    Set LeggiRecord = valori
                    Exit Function
                Case """"
                    If Len(campo) > 0 Or chiuso Then Err.Raise 5, , "Virgolette CSV fuori posizione."
                    virgolette = True
                Case Else
                    If chiuso Then Err.Raise 5, , "Testo dopo la chiusura di un campo CSV."
                    campo = campo & c
            End Select
        End If
    Loop
    If virgolette Then Err.Raise 5, , "Campo CSV con virgolette non chiuse."
    valori.Add campo
    Set LeggiRecord = valori
End Function

Private Function IndiceCampo(ByVal valori As Collection, ByVal Nome As String) As Long
    Dim i As Long
    For i = 1 To valori.Count
        If StrComp(Trim$(valori(i)), Nome, vbTextCompare) = 0 Then
            If IndiceCampo <> 0 Then Err.Raise 5, , "Intestazione ripetuta: " & Nome
            IndiceCampo = i
        End If
    Next i
End Function

Private Function contiene(ByVal valori As Collection, ByVal Nome As String) As Boolean
    contiene = IndiceCampo(valori, Nome) > 0
End Function

Private Function Dizionario() As Object
    Dim d As Object
    Set d = CreateObject("Scripting.Dictionary")
    d.CompareMode = vbTextCompare
    Set Dizionario = d
End Function

Private Function TestoSql(ByVal testo As String) As String
    TestoSql = "'" & Replace(testo, "'", "''") & "'"
End Function

Private Sub Scarta(ByVal motivo As String)
    Err.Raise ERRORE_RIGA, , motivo
End Sub

Private Function LeggiRegioni(ByVal db As Object) As Object
    Dim r As Object, d As Object
    Set d = Dizionario()
    Set r = db.OpenRecordset("SELECT [Regione],[Codice] FROM [Regioni] WHERE [Regione] Is Not Null", ISTANTANEA)
    Do Until r.EOF
        AggiungiCodice d, CStr(r!Regione), Nz(r!Codice, "")
        If Len(Nz(r!Codice, "")) > 0 Then AggiungiCodice d, CStr(r!Codice), CStr(r!Codice)
        r.MoveNext
    Loop
    r.Close
    Set LeggiRegioni = d
End Function

Private Function LeggiDistanze(ByVal db As Object) As Object
    Dim r As Object, d As Object, aliasGara As String
    Set d = Dizionario()
    Set r = db.OpenRecordset("SELECT [IdGara],[Descrizione],[Staffetta] FROM [Distanze]", ISTANTANEA)
    Do Until r.EOF
        AggiungiCodice d, CStr(r!IdGara), CStr(r!IdGara)
        If Not IsNull(r!Descrizione) Then
            AggiungiCodice d, CStr(r!Descrizione), CStr(r!IdGara)
            If r!Staffetta Then
                aliasGara = CStr(r!Descrizione)
                If StrComp(Left$(aliasGara, 10), "Staffetta ", vbTextCompare) = 0 Then
                    aliasGara = mID$(aliasGara, 11)
                    AggiungiCodice d, aliasGara, CStr(r!IdGara)
                    If StrComp(Right$(aliasGara, 6), " Misti", vbTextCompare) = 0 Then
                        AggiungiCodice d, Left$(aliasGara, Len(aliasGara) - 1) & "a", CStr(r!IdGara)
                    End If
                End If
            End If
        End If
        r.MoveNext
    Loop
    r.Close
    Set LeggiDistanze = d
End Function

Private Sub AggiungiCodice(ByVal diz As Object, ByVal Nome As String, ByVal Codice As String)
    Nome = Trim$(Nome)
    If diz.Exists(Nome) Then
        If diz(Nome) <> Codice Then diz(Nome) = ""
    Else
        diz.Add Nome, Codice
    End If
End Sub

Private Function LeggiCategorie(ByVal db As Object) As Object
    Dim r As Object, d As Object
    Set d = Dizionario()
    Set r = db.OpenRecordset("SELECT [TipoAtleta],[Sesso],[AnnoNascita],[Categoria],[EtaStaffetta] FROM [Categorie]", ISTANTANEA)
    Do Until r.EOF
        If Not IsNull(r!AnnoNascita) And Len(Nz(r!Categoria, "")) > 0 Then
            d.Add ChiaveCategoria(Nz(r!TipoAtleta.Value, ""), Nz(r!Sesso.Value, ""), CLng(r!AnnoNascita.Value)), _
                Array(CStr(r!Categoria.Value), r!EtaStaffetta.Value)
        End If
        r.MoveNext
    Loop
    r.Close
    Set LeggiCategorie = d
End Function

Private Sub LeggiCodCategorie(ByVal db As Object, ByVal codici As Object, ByVal tipi As Object)
    Dim r As Object, Tipo As String, Codice As String
    Set r = db.OpenRecordset("SELECT [Categoria],[DescCategoria],[DescCategoria2],[TipoAtleta] FROM [DescCategorie]", ISTANTANEA)
    Do Until r.EOF
        Codice = CStr(r!Categoria)
        Tipo = UCase$(Trim$(Nz(r!TipoAtleta, "")))
        codici.Add Codice, Tipo
        If Tipo = "A" Or Tipo = "M" Then
            AggiungiTipoCategoria tipi, Codice, Tipo
            AggiungiTipoCategoria tipi, Nz(r!DescCategoria, ""), Tipo
            AggiungiTipoCategoria tipi, Nz(r!DescCategoria2, ""), Tipo
        End If
        r.MoveNext
    Loop
    r.Close
    If codici.Exists("J") Then AggiungiTipoCategoria tipi, "Junior", CStr(codici("J"))
    If codici.Exists("R") Then AggiungiTipoCategoria tipi, "Ragazzi 2° e 3° anno", CStr(codici("R"))
    ' Nel CSV UISP la dicitura Unica identifica il settore Agonisti.
    tipi(ChiaveDicitura("Unica")) = "A"
End Sub

Private Sub AggiungiTipoCategoria(ByVal tipi As Object, ByVal dicitura As String, ByVal Tipo As String)
    Dim chiave As String
    chiave = ChiaveDicitura(dicitura)
    If Len(chiave) > 0 And (Tipo = "A" Or Tipo = "M") Then AggiungiCodice tipi, chiave, Tipo
End Sub

Private Function ChiaveDicitura(ByVal dicitura As String) As String
    dicitura = Replace(dicitura, ChrW(160), " ")
    dicitura = Replace(dicitura, ChrW(&H2013), "-")
    ChiaveDicitura = Replace(Replace(Trim$(dicitura), " ", ""), vbTab, "")
End Function

Private Function DicituraCsv(ByVal garaCsv As String) As String
    Dim p As Long
    p = InStr(garaCsv, ChrW(&H2014))
    If p > 0 Then DicituraCsv = Trim$(mID$(garaCsv, p + 1))
End Function

Private Function TipoDaDicitura(ByVal tipi As Object, ByVal dicitura As String) As String
    Dim chiave As String, p As Long
    chiave = ChiaveDicitura(dicitura)
    If tipi.Exists(chiave) Then
        TipoDaDicitura = tipi(chiave)
    ElseIf UCase$(Left$(chiave, 4)) = "CAT." And Right$(chiave, 1) = ")" Then
        ' La fascia della staffetta è la parte tra parentesi, es. CAT. A (80-119).
        p = InStr(chiave, "(")
        If p > 0 Then
            chiave = mID$(chiave, p + 1, Len(chiave) - p - 1)
            If tipi.Exists(chiave) Then TipoDaDicitura = tipi(chiave)
        End If
    End If
End Function

Private Function LeggiTipiIndividuali(ByVal rs As Object, ByVal tipi As Object) As Object
    Dim esiti As Object, cf As String, Tipo As String
    Set esiti = Dizionario()
    If Not (rs.EOF And rs.BOF) Then
        rs.MoveFirst
        Do While Not rs.EOF
            cf = UCase$(Trim$(Nz(rs!CFAtleta, "")))
            If Len(cf) > 0 And Not RigaStaffettaUisp(rs) Then
                Tipo = TipoDaDicitura(tipi, DicituraCsv(Nz(rs!garaCsv, "")))
                If Len(Tipo) > 0 Then AggiungiCodice esiti, cf, Tipo
            End If
            rs.MoveNext
        Loop
    End If
    Set LeggiTipiIndividuali = esiti
End Function

Private Function ChiaveCategoria(ByVal Tipo As String, ByVal Sesso As String, ByVal anno As Long) As String
    ChiaveCategoria = Tipo & "|" & Sesso & "|" & anno
End Function

Private Function FiltroProgramma(ByVal idMeeting As Long, ByVal Turno As Long) As String
    Dim sql As String
    sql = " FROM [GareLocalità] AS G WHERE G.[IdLocalità]=" & idMeeting & " AND Nz(G.[Livello],'')<>'F'"
    If Turno > 0 Then sql = sql & " AND G.[Turno]=" & Turno
    FiltroProgramma = sql
End Function

Private Function CaricaGare(ByVal db As Object, ByVal idMeeting As Long, ByVal Turno As Long) As Object
    Dim r As Object, d As Object, elenco As Collection, IdGara As String
    Set d = Dizionario()
    Set r = db.OpenRecordset("SELECT G.[IdGaraLocalità],G.[IdGara],G.[Sesso],G.[Categoria]" _
        & FiltroProgramma(idMeeting, Turno), ISTANTANEA)
    Do Until r.EOF
        If Not IsNull(r!IdGara) Then
            IdGara = r!IdGara
            If Not d.Exists(IdGara) Then
                Set elenco = New Collection
                d.Add IdGara, elenco
            Else
                Set elenco = d(IdGara)
            End If
            elenco.Add Array(CLng(r!IdGaraLocalità.Value), UCase$(Nz(r!Sesso.Value, "")), _
                UCase$(Nz(r!Categoria.Value, "")))
        End If
        r.MoveNext
    Loop
    r.Close
    Set CaricaGare = d
End Function

Private Function RisolviGara(ByVal gare As Object, ByVal Codice As String, _
    ByVal Sesso As String, ByVal Categoria As String, _
    Optional ByVal assenzaConsentita As Boolean = False) As Variant
    Dim g As Variant, scelta As Variant, valore As Long, migliore As Long, n As Long
    If Not gare.Exists(Codice) Then
        If assenzaConsentita Then Exit Function
        Scarta "Gara assente dal programma selezionato: " & Codice
    End If
    For Each g In gare(Codice)
        If (g(1) = Sesso Or g(1) = "Z") And (g(2) = Categoria Or g(2) = "D") Then
            valore = 1
            If g(1) = Sesso Then valore = valore + 2
            If g(2) = Categoria Then valore = valore + 1
            If valore > migliore Then
                migliore = valore
                scelta = g
                n = 1
            ElseIf valore = migliore Then
                n = n + 1
            End If
        End If
    Next g
    If n = 0 Then
        If assenzaConsentita Then Exit Function
        Scarta "Nessuna gara compatibile con sesso e categoria nel programma: " & Codice
    End If
    If n > 1 Then Scarta "Più gare compatibili: selezionare il turno per " & Codice
    RisolviGara = scelta
End Function

Private Sub NormalizzaPassata(ByVal db As Object, ByVal rs As Object, ByVal seconda As Boolean, _
    ByVal Societa As Object, _
    ByVal atleti As Object, ByVal regioni As Object, ByVal distanze As Object, _
    ByVal classi As Object, ByVal codCategorie As Object, ByVal gare As Object, ByVal iscrizioni As Object, _
    ByVal tipiCsv As Object, ByVal tipiIndividuali As Object, ByRef numeroRiga As Long)
    numeroRiga = 0
    If rs.EOF And rs.BOF Then Exit Sub
    rs.MoveFirst
    Do While Not rs.EOF
        If rs!stato = "GREZZA" Then
            If seconda = RigaStaffettaUisp(rs) Then
                numeroRiga = CLng(rs!RigaCsv.Value)
                NormalizzaRiga db, rs, seconda, Societa, atleti, regioni, _
                    distanze, classi, codCategorie, gare, iscrizioni, tipiCsv, tipiIndividuali
            End If
        End If
        rs.MoveNext
    Loop
End Sub

Private Sub NormalizzaRiga(ByVal db As Object, ByVal rs As Object, ByVal Staff As Boolean, _
    ByVal Societa As Object, _
    ByVal atleti As Object, ByVal regioni As Object, ByVal distanze As Object, _
    ByVal classi As Object, ByVal codCategorie As Object, ByVal gare As Object, ByVal iscrizioni As Object, _
    ByVal tipiCsv As Object, ByVal tipiIndividuali As Object)
    Dim cf As String, club As String, nomClub As String, Reg As String, Gara As String
    Dim Cognome As String, Nome As String, Sesso As String, nascita As Date, Tipo As String, Categoria As String
    Dim componenti As Variant, tempi As Variant, dati As Variant, g As Variant, team As Variant
    Dim i As Long, p As Long, k As String, errore As String, Numero As Long
    Dim dicitura As String, chiave As String, cartellino As String, assenza As Boolean
    Dim datiComponenti As Variant, nominativi As Variant, componente As Variant
    On Error GoTo anomalia
    cartellino = Trim$(Nz(rs!CodiceIscrizioneCsv, ""))
    If Len(cartellino) > 50 Then Scarta "Codice iscrizione più lungo del campo NumeroCartellino."
    If Not IsNull(rs!AssenzaCsv) Then assenza = LeggiAssenzaUisp(CStr(rs!AssenzaCsv))
    club = UCase$(Trim$(Nz(rs!CFSocieta, "")))
    If Not (CodiceConCaratteriAmmessi(club, 11, "0123456789") _
        Or CodiceConCaratteriAmmessi(club, 16, "ABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789")) Then _
        Scarta "Codice fiscale società mancante o non valido."
    nomClub = Trim$(Nz(rs!SocietaCsv, ""))
    If Len(nomClub) = 0 Or Len(nomClub) > 70 Then Scarta "Denominazione società mancante o troppo lunga."
    Reg = Trim$(Nz(rs!RegioneCsv, ""))
    If Not regioni.Exists(Reg) Then Scarta "Regione non presente in archivio: " & Reg
    Reg = regioni(Reg)
    If Len(Reg) = 0 Then Scarta "Regione con corrispondenza ambigua."
    If Societa.Exists(club) Then
        dati = Societa(club)
        If StrComp(dati(0), nomClub, vbTextCompare) <> 0 Or dati(1) <> Reg Then Scarta "Dati discordanti per lo stesso codice società."
    Else
        VerificaVecchiaChiave db, "Società", "CodSocietà", club
    End If
    Gara = Nz(rs!garaCsv, "")
    dicitura = DicituraCsv(Gara)
    Tipo = TipoDaDicitura(tipiCsv, dicitura)
    If Len(Tipo) = 0 Then Scarta "Tipo atleta non univoco per la categoria CSV: " & dicitura
    p = InStr(Gara, ChrW(&H2014))
    If p > 0 Then Gara = Left$(Gara, p - 1)
    Gara = Trim$(Gara)
    If Not distanze.Exists(Gara) Then Scarta "Gara non riconosciuta: " & Gara
    Gara = distanze(Gara)
    If Len(Gara) = 0 Then Scarta "Descrizione gara ambigua in Distanze."
    tempi = LeggiTempo(Trim$(Nz(rs!TempoCsv, "")))
    If Staff Then
        If Len(Trim$(Nz(rs!CFAtleta, ""))) > 0 Then Scarta "Riga con codice individuale e componenti."
        Set team = Dizionario()
        If Len(Trim$(Nz(rs!DatiComponentiCsv, ""))) > 0 Then
            datiComponenti = Split(CStr(rs!DatiComponentiCsv), ",")
            nominativi = Split(Nz(rs!ComponentiCsv, ""), ",")
            If UBound(datiComponenti) <> 3 Or UBound(nominativi) <> 3 Then _
                Scarta "Sono attesi quattro componenti e quattro nominativi."
            componenti = Array("", "", "", "")
        Else
            componenti = Split(UCase$(Nz(rs!CFComponenti, "")), ",")
            If UBound(componenti) <> 3 Then Scarta "La staffetta richiede quattro codici fiscali."
        End If
        For i = 0 To 3
            If IsArray(datiComponenti) Then
                componente = Split(Trim$(datiComponenti(i)), " - ")
                If UBound(componente) <> 3 Then Scarta "Dati incompleti per un componente."
                componenti(i) = UCase$(Trim$(componente(0)))
            End If
            cf = Trim$(componenti(i))
            componenti(i) = cf
            ControllaCfAtleta cf
            VerificaTipoIndividuale tipiIndividuali, cf
            If team.Exists(cf) Then Scarta "Componente ripetuto nella stessa formazione."
            If atleti.Exists(cf) Then
                dati = atleti(cf)
            Else
                dati = AtletaDaArchivio(db, cf, classi)
            End If
            If IsArray(datiComponenti) Then
                Sesso = SessoAtleta(Trim$(componente(2)))
                nascita = DataNascitaCsv(Trim$(componente(3)))
                If IsEmpty(dati) Then
                    dati = DatiSoloStaffetta(CStr(nominativi(i)), CStr(componente(1)), Sesso, nascita, club, Reg, classi)
                Else
                    If dati(2) <> Sesso Or AnnoAtletaUisp(dati) <> Year(nascita) Then _
                        Scarta "Sesso o anno di nascita discordante per un componente."
                    If Not IsNull(dati(3)) Then
                        If CDate(dati(3)) <> nascita Then Scarta "Data di nascita discordante per un componente."
                    End If
                End If
            ElseIf IsEmpty(dati) Then
                Scarta "Componente " & cf & " assente dalle individuali e da MeetingAtleti."
            End If
            team.Add cf, dati
        Next i
        dati = CategoriaStaffettaCalcolata(team, componenti, classi, codCategorie, Tipo)
        Sesso = dati(0)
        Categoria = dati(1)
        g = RisolviGara(gare, Gara, Sesso, Categoria)
        k = g(0) & "|" & club & "|" & Join(componenti, ",")
    Else
        cf = UCase$(Trim$(Nz(rs!CFAtleta, "")))
        ControllaCfAtleta cf
        VerificaTipoIndividuale tipiIndividuali, cf
        Cognome = Trim$(Nz(rs!CognomeCsv, ""))
        Nome = Trim$(Nz(rs!NomeCsv, ""))
        If Len(Cognome) = 0 Or Len(Nome) = 0 Or Len(Cognome) > 40 Or Len(Nome) > 40 _
            Or Len(Cognome & " " & Nome) > 50 Then Scarta "Nome o cognome mancante o troppo lungo."
        Sesso = SessoAtleta(Trim$(Nz(rs!sessoCsv, "")))
        nascita = DataNascitaCsv(Trim$(Nz(rs!NascitaCsv, "")))
        If atleti.Exists(cf) Then
            dati = atleti(cf)
            If dati(0) <> Cognome Or dati(1) <> Nome Or dati(2) <> Sesso _
                Or dati(3) <> nascita Or dati(4) <> club Then Scarta "Dati discordanti per lo stesso atleta."
            Categoria = dati(7)
        Else
            VerificaVecchiaChiave db, "MeetingAtleti", "CodiceAtleta", cf
            chiave = ChiaveCategoria(Tipo, Sesso, Year(nascita))
            If Not classi.Exists(chiave) Then _
                Scarta "Categoria Access mancante per il tipo " & Tipo & ", sesso " & Sesso & " e anno " & Year(nascita) & "."
            dati = classi(chiave)
            Categoria = dati(0)
        End If
        g = RisolviGara(gare, Gara, Sesso, Categoria)
        k = g(0) & "|" & cf
    End If
    If iscrizioni.Exists(k) Then Scarta "Iscrizione ripetuta nel CSV (prima riga " & iscrizioni(k) & ")."
    rs.Edit
    rs!NormSoc = club
    rs!NormRegione = Reg
    rs!NormGara = Gara
    rs!NormIdGara = g(0)
    rs!NormSesso = Sesso
    If Len(Tipo) > 0 Then rs!NormTipo = Tipo
    rs!NormCategoria = Categoria
    rs!NormMin = tempi(0)
    rs!NormSec = tempi(1)
    rs!NormCent = tempi(2)
    rs!NormAssenza = assenza
    If Staff Then
        rs!NormComponenti = Join(componenti, ",")
        rs!NormStaffetta = 1
    Else
        rs!NormAtleta = cf
        rs!NormData = nascita
    End If
    rs!stato = "PRONTA"
    rs.Update
    iscrizioni.Add k, rs!RigaCsv
    If Not Societa.Exists(club) Then Societa.Add club, Array(nomClub, Reg)
    If Staff Then
        For Each componente In team.Keys
            If Not atleti.Exists(componente) Then atleti.Add componente, team(componente)
        Next componente
    ElseIf Not atleti.Exists(cf) Then
        atleti.Add cf, Array(Cognome, Nome, Sesso, nascita, club, Reg, Tipo, Categoria)
    End If
    Exit Sub
anomalia:
    Numero = Err.Number
    errore = Err.Description
    If Numero <> ERRORE_RIGA Then Err.Raise Numero, , errore
    rs.Edit
    rs!stato = "SCARTATA"
    rs!motivo = errore
    rs.Update
End Sub

Private Sub ControllaCfAtleta(ByVal Codice As String)
    If Not CodiceConCaratteriAmmessi(Codice, 16, "ABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789") Then _
        Scarta "Codice fiscale atleta mancante o non valido."
End Sub

Private Function CodiceConCaratteriAmmessi(ByVal Codice As String, ByVal lunghezza As Long, _
    ByVal caratteri As String) As Boolean
    Dim i As Long
    If Len(Codice) <> lunghezza Then Exit Function
    For i = 1 To lunghezza
        If InStr(1, caratteri, mID$(Codice, i, 1), vbBinaryCompare) = 0 Then Exit Function
    Next i
    CodiceConCaratteriAmmessi = True
End Function

Private Function SessoAtleta(ByVal testo As String) As String
    Select Case UCase$(testo)
        Case "F", "FEMMINA": SessoAtleta = "F"
        Case "M", "MASCHIO": SessoAtleta = "M"
        Case Else: Scarta "Sesso atleta mancante o non valido."
    End Select
End Function

Private Function DataNascitaCsv(ByVal testo As String) As Date
    Dim d As Date
    If Not testo Like "##/##/####" Then Scarta "Data di nascita attesa in formato gg/mm/aaaa."
    If Val(Right$(testo, 4)) < 1900 Then Scarta "Anno di nascita non valido."
    d = DateSerial(CInt(Right$(testo, 4)), CInt(mID$(testo, 4, 2)), CInt(Left$(testo, 2)))
    If Day(d) <> Val(Left$(testo, 2)) Or Month(d) <> Val(mID$(testo, 4, 2)) _
        Or Year(d) <> Val(Right$(testo, 4)) Then Scarta "Data di nascita non valida."
    DataNascitaCsv = d
End Function

Private Function LeggiTempo(ByVal testo As String) As Variant
    Dim m As Long, s As Long, c As Long, p As Long, parte As String
    If Len(testo) = 0 Then
        LeggiTempo = Array(0, 0, 0)
        Exit Function
    End If
    p = InStr(testo, ":")
    If p > 0 Then
        parte = Left$(testo, p - 1)
        If Not (parte Like "#" Or parte Like "##") Then Scarta "Minuti del tempo non validi."
        m = CLng(parte)
        testo = mID$(testo, p + 1)
    End If
    If Not testo Like "[0-5]#.##" Then Scarta "Tempo non valido. Formati ammessi ss.cc o m:ss.cc."
    s = CLng(Left$(testo, 2))
    c = CLng(Right$(testo, 2))
    LeggiTempo = Array(m, s, c)
End Function

Private Sub VerificaTipoIndividuale(ByVal tipi As Object, ByVal cf As String)
    If tipi.Exists(cf) Then
        If Len(tipi(cf)) = 0 Then Scarta "Categorie CSV con tipi diversi per lo stesso atleta: " & cf
    End If
End Sub

Private Sub VerificaVecchiaChiave(ByVal db As Object, ByVal tabella As String, _
    ByVal nomeChiave As String, ByVal cf As String)
    Dim r As Object, trovato As Boolean
    Set r = db.OpenRecordset("SELECT [" & nomeChiave & "] FROM [" & tabella & _
        "] WHERE [CodFiscale]=" & TestoSql(cf) & " AND [" & nomeChiave & "]<>" & TestoSql(cf), ISTANTANEA)
    trovato = Not r.EOF
    r.Close
    If trovato Then Scarta "Codice fiscale già presente con chiave diversa in " & tabella & "."
End Sub

Private Function AtletaDaArchivio(ByVal db As Object, ByVal cf As String, ByVal classi As Object) As Variant
    Dim r As Object, anno As Long, Sesso As String, Tipo As String, Cat As Variant, data As Variant, nomeCompleto As String
    Set r = db.OpenRecordset("SELECT [Atleta],[Sesso],[TipoAtleta],[DataNascita],[AnnoNascita] FROM [MeetingAtleti] WHERE [CodiceAtleta]=" _
        & TestoSql(cf), ISTANTANEA)
    If r.EOF Then
        r.Close
        VerificaVecchiaChiave db, "MeetingAtleti", "CodiceAtleta", cf
        Exit Function
    End If
    Sesso = UCase$(Nz(r!Sesso, ""))
    Tipo = UCase$(Nz(r!TipoAtleta, ""))
    data = r!DataNascita.Value
    nomeCompleto = Nz(r!Atleta, "")
    anno = Nz(r!AnnoNascita, 0)
    r.Close
    If Not IsNull(data) Then anno = Year(data)
    If anno <= 0 Or (Sesso <> "F" And Sesso <> "M") Or (Tipo <> "A" And Tipo <> "M") Then _
        Scarta "Anagrafica incompleta del componente " & cf & "."
    If Not classi.Exists(ChiaveCategoria(Tipo, Sesso, anno)) Then _
        Scarta "Categoria Access mancante per il componente " & cf & "."
    Cat = classi(ChiaveCategoria(Tipo, Sesso, anno))
    AtletaDaArchivio = Array(nomeCompleto, "", Sesso, data, "", "", Tipo, Cat(0), anno)
End Function

Private Function RigaStaffettaUisp(ByVal r As Object) As Boolean
    RigaStaffettaUisp = Len(Trim$(Nz(r!CFComponenti, ""))) > 0 _
        Or Len(Trim$(Nz(r!ComponentiCsv, ""))) > 0 Or Len(Trim$(Nz(r!DatiComponentiCsv, ""))) > 0
End Function

Private Function LeggiAssenzaUisp(ByVal testo As String) As Boolean
    Select Case UCase$(Trim$(testo))
        Case "", "0", "NO", "FALSE", "FALSO", "N"
        Case "1", "-1", "SI", "SÌ", "TRUE", "VERO", "S", "X", "ASSENTE"
            LeggiAssenzaUisp = True
        Case Else
            Scarta "Valore non riconosciuto in Assenza dichiarata."
    End Select
End Function

Private Function AnnoAtletaUisp(ByVal dati As Variant) As Long
    If UBound(dati) >= 8 Then
        AnnoAtletaUisp = dati(8)
    Else
        AnnoAtletaUisp = Year(dati(3))
    End If
End Function

Private Function DatiSoloStaffetta(ByVal nominativo As String, ByVal tipoCsv As String, _
    ByVal sessoCsv As String, ByVal nascita As Date, ByVal club As String, ByVal Regione As String, _
    ByVal classi As Object) As Variant
    Dim Tipo As String, chiave As String, Categoria As Variant
    nominativo = Trim$(nominativo)
    If Len(nominativo) = 0 Or Len(nominativo) > 50 Then Scarta "Nominativo del componente mancante o troppo lungo."
    Select Case UCase$(Trim$(tipoCsv))
        Case "MASTER": Tipo = "M"
        Case "GIOVANI", "AGONISTA", "AGONISTI": Tipo = "A"
        Case Else: Scarta "Tipo atleta del componente non riconosciuto."
    End Select
    chiave = ChiaveCategoria(Tipo, sessoCsv, Year(nascita))
    If Not classi.Exists(chiave) Then Scarta "Categoria Access mancante per il componente."
    Categoria = classi(chiave)
    DatiSoloStaffetta = Array(Null, Null, sessoCsv, nascita, club, Regione, Tipo, Categoria(0), Year(nascita), nominativo)
End Function

Private Sub SalvaSoloStaffettaUisp(ByVal db As Object, ByVal Codice As String, ByVal dati As Variant)
    Dim r As Object
    If UBound(dati) <> 9 Then Exit Sub
    Set r = db.OpenRecordset("SELECT * FROM [MeetingAtleti] WHERE [CodiceAtleta]=" & TestoSql(Codice), DINAMICO)
    If r.EOF Then
        r.AddNew
        r!CodiceAtleta = Codice
        r!CodFiscale = Codice
        r!Atleta = dati(9)
        r!Sesso = dati(2)
        r!DataNascita = dati(3)
        r!AnnoNascita = dati(8)
        r!CodSocietà = dati(4)
        r!CodiceRegione = dati(5)
        r!TipoAtleta = dati(6)
        r.Update
    End If
    r.Close
End Sub

Private Function NomeStaffettistaUisp(ByVal dati As Variant) As String
    If UBound(dati) = 9 Then
        NomeStaffettistaUisp = dati(9)
    Else
        NomeStaffettistaUisp = Trim$(dati(0) & " " & dati(1))
    End If
End Function

Private Function CategoriaStaffettaCalcolata(ByVal atleti As Object, ByVal membri As Variant, _
    ByVal classi As Object, ByVal categorie As Object, ByVal tipoTeam As String) As Variant
    Dim i As Long, a As Variant, Cat As Variant, categorieA(0 To 3) As String
    Dim anno As Long, somma As Long, Sesso As String, Tipo As String
    Dim c As String, nF As Long, chiave As String
    For i = 0 To 3
        a = atleti(membri(i))
        anno = AnnoAtletaUisp(a)
        If a(2) = "F" Then nF = nF + 1
        chiave = ChiaveCategoria(tipoTeam, a(2), anno)
        If Not classi.Exists(chiave) Then _
            Scarta "Categoria Access mancante per un componente nel tipo staffetta " & tipoTeam & "."
        Cat = classi(chiave)
        If tipoTeam = "A" Then
            categorieA(i) = Cat(0)
            Tipo = categorieA(i)
            If Right$(Tipo, 1) Like "#" Then Tipo = Left$(Tipo, Len(Tipo) - 1)
            If Not categorie.Exists(Tipo) Then Scarta "Categoria base agonisti non presente: " & Tipo
        Else
            If IsNull(Cat(1)) Then Scarta "Età staffetta non configurata nella tabella Categorie."
            somma = somma + CLng(Cat(1))
        End If
    Next i
    If tipoTeam = "A" Then
        c = CStr(Nz(AggCatStaffettaAgonisti(categorieA(0), categorieA(1), categorieA(2), categorieA(3)), ""))
    Else
        ' 999 è la fascia UISP 320 e oltre in DescCategorie e CatStaffettaIscrizioni.
        If somma >= 320 And categorie.Exists("999") Then
            c = "999"
        Else
            c = CStr(Nz(AggCatStaffettaMaster(CInt(somma)), ""))
        End If
    End If
    If Len(c) = 0 Or Not categorie.Exists(c) Then Scarta "Categoria staffetta calcolata non configurata."
    If categorie(c) <> tipoTeam Then Scarta "Categoria staffetta calcolata non coerente con il tipo CSV."
    Select Case nF
        Case 0: Sesso = "M"
        Case 4: Sesso = "F"
        Case Else: Sesso = "Z"
    End Select
    CategoriaStaffettaCalcolata = Array(Sesso, c)
End Function

Private Sub SalvaSocieta(ByVal db As Object, ByVal Codice As String, ByVal dati As Variant, ByVal fin As Boolean)
    Dim r As Object
    Set r = db.OpenRecordset("SELECT * FROM [Società] WHERE [CodSocietà]=" & TestoSql(Codice), DINAMICO)
    If r.EOF Then
        r.AddNew
        r!CodSocietà = Codice
        r!DescRicevuta = Left$(dati(0), 50)
    Else
        r.Edit
    End If
    r!Società = dati(0)
    r!CodRegSocietà = dati(1)
    r!Regione = dati(1)
    If fin Then
        r!CodProgrSocietà = CLng(Codice)
    Else
        r!CodFiscale = Codice
    End If
    r.Update
    r.Close
End Sub

Private Sub SalvaAtleta(ByVal db As Object, ByVal Codice As String, ByVal dati As Variant, ByVal fin As Boolean)
    Dim r As Object
    Set r = db.OpenRecordset("SELECT * FROM [MeetingAtleti] WHERE [CodiceAtleta]=" & TestoSql(Codice), DINAMICO)
    If r.EOF Then
        r.AddNew
        r!CodiceAtleta = Codice
    Else
        r.Edit
    End If
    If Not fin Then r!CodFiscale = Codice
    r!Cognome = dati(0)
    r!Nome = dati(1)
    r!Atleta = dati(0) & " " & dati(1)
    r!Sesso = dati(2)
    r!DataNascita = dati(3)
    r!AnnoNascita = Year(dati(3))
    r!CodSocietà = dati(4)
    r!CodiceRegione = dati(5)
    r!TipoAtleta = dati(6)
    r.Update
    r.Close
End Sub

Private Sub AccodaIscritto(ByVal db As Object, ByVal idMeeting As Long, _
    ByVal Codice As String)
    Dim r As Object
    Set r = db.OpenRecordset("SELECT * FROM [MeetingIscritti] WHERE [IdLocalità]=" & idMeeting _
        & " AND [CodiceAtleta]=" & TestoSql(Codice), DINAMICO)
    If r.EOF Then
        r.AddNew
        r!IdLocalità = idMeeting
        r!CodiceAtleta = Codice
        r!OnLine = True
        r.Update
    End If
    r.Close
End Sub

Private Sub AccodaSoloStaffetta(ByVal db As Object, ByVal idMeeting As Long, ByVal Codice As String)
    Dim r As Object, filtro As String, iscritto As Boolean
    filtro = " WHERE [IdLocalità]=" & idMeeting & " AND [CodiceAtleta]=" & TestoSql(Codice)
    Set r = db.OpenRecordset("SELECT [CodiceAtleta] FROM [MeetingIscritti]" & filtro, ISTANTANEA)
    iscritto = Not r.EOF
    r.Close
    If iscritto Then Exit Sub
    Set r = db.OpenRecordset("SELECT * FROM [AtletiSoloStaffetta]" & filtro, DINAMICO)
    If r.EOF Then
        r.AddNew
        r!IdLocalità = idMeeting
        r!CodiceAtleta = Codice
        r.Update
    End If
    r.Close
End Sub

Private Function LeggiStatoGareUisp(ByVal db As Object, ByVal programma As String) As Object
    Dim r As Object, stati As Object, tabella As Variant, Tempo As String
    Dim segnali As String, IdGara As String, stato As Long
    Set stati = Dizionario()
    For Each tabella In Array("MeetingIscrizioni", "Staffette")
        If tabella = "Staffette" Then
            Tempo = "TempoStaffetta"
            segnali = " OR Nz([Passaggio1],0)>0 OR Nz([Passaggio2],0)>0 OR Nz([Passaggio3],0)>0"
        Else
            Tempo = "TempoGara"
            segnali = " OR Nz([OrdineArrivo],0)>0"
        End If
        Set r = db.OpenRecordset("SELECT [IdGaraLocalità]," & _
            " IIf(Nz([EsitoGara],2)<>2 OR Nz([" & Tempo & "],0)>0" & _
            " OR Nz([Piazzamento],0) Not In (0,99)" & segnali & _
            ",2,IIf(Nz([Serie],0)>0 OR Nz([Batteria],0)>0 OR Nz([SerieCrono],0)>0" & _
            " OR Nz([Corsia],98) Not In (0,98),1,0)) AS [StatoUisp]" & _
            " FROM [" & tabella & "] WHERE [IdGaraLocalità] IN (" & programma & ")", ISTANTANEA)
        Do While Not r.EOF
            IdGara = CStr(r!IdGaraLocalità.Value)
            stato = CLng(r!StatoUisp.Value)
            If Not stati.Exists(IdGara) Then stati.Add IdGara, 0
            If stato > stati(IdGara) Then stati(IdGara) = stato
            r.MoveNext
        Loop
        r.Close
    Next tabella
    Set r = db.OpenRecordset("SELECT DISTINCT [IdGaraLocalità] FROM [Passaggi]" & _
        " WHERE (Nz([Ore],0)>0 OR Nz([Min],0)>0 OR Nz([Sec],0)>0 OR Nz([Cent],0)>0" & _
        " OR Val(Replace(Replace(Replace(Nz([Tempo],''),'.',''),':',''),',',''))>0)" & _
        " AND [IdGaraLocalità] IN (" & programma & ")", ISTANTANEA)
    Do While Not r.EOF
        stati(CStr(r!IdGaraLocalità.Value)) = 2
        r.MoveNext
    Loop
    r.Close
    Set LeggiStatoGareUisp = stati
End Function

Private Function StatoGaraUisp(ByVal stati As Object, ByVal IdGara As Long) As Long
    If stati.Exists(CStr(IdGara)) Then StatoGaraUisp = stati(CStr(IdGara))
End Function

Private Sub SegnaSerieUisp(ByVal avvisi As Object, ByVal stati As Object, ByVal IdGara As Long)
    Dim chiave As String
    If StatoGaraUisp(stati, IdGara) <> 1 Then Exit Sub
    chiave = CStr(IdGara)
    If Not avvisi.Exists(chiave) Then avvisi.Add chiave, 0
    avvisi(chiave) = CLng(avvisi(chiave)) + 1
End Sub

Private Function ChiaveGruppoStaffUisp(ByVal IdGara As Long, ByVal Societa As String, _
    ByVal Sesso As String, ByVal Categoria As String) As String
    ChiaveGruppoStaffUisp = IdGara & "|" & Societa & "|" & Sesso & "|" & Categoria
End Function

Private Function GruppoStaffCsvUisp(ByVal r As Object) As String
    GruppoStaffCsvUisp = ChiaveGruppoStaffUisp(r!NormIdGara.Value, r!NormSoc.Value, _
        r!NormSesso.Value, r!NormCategoria.Value)
End Function

Private Function GruppoStaffDbUisp(ByVal r As Object) As String
    GruppoStaffDbUisp = ChiaveGruppoStaffUisp(r!IdGaraLocalità.Value, Nz(r!CodSocietà.Value, ""), _
        Nz(r!Sesso.Value, ""), Nz(r!CategoriaStaffetta.Value, ""))
End Function

Private Function MembriStaffDbUisp(ByVal r As Object) As String
    MembriStaffDbUisp = Nz(r!CodiceAtleta1.Value, "") & "," & Nz(r!CodiceAtleta2.Value, "") & "," & _
        Nz(r!CodiceAtleta3.Value, "") & "," & Nz(r!CodiceAtleta4.Value, "")
End Function

Private Sub LeggiChiaviCsvUisp(ByVal rs As Object, ByVal individuali As Object, _
    ByVal formazioni As Object, ByVal gruppiStaff As Object)
    Dim gruppoStaff As String
    Do While Not rs.EOF
        If rs!stato.Value = "PRONTA" Then
            If IsNull(rs!NormStaffetta.Value) Then
                individuali(rs!NormIdGara.Value & "|" & rs!NormAtleta.Value) = True
            Else
                gruppoStaff = GruppoStaffCsvUisp(rs)
                formazioni(gruppoStaff & "|" & rs!NormComponenti.Value) = True
                If Not gruppiStaff.Exists(gruppoStaff) Then gruppiStaff.Add gruppoStaff, 0
                gruppiStaff(gruppoStaff) = CLng(gruppiStaff(gruppoStaff)) + 1
            End If
        End If
        rs.MoveNext
    Loop
    rs.MoveFirst
End Sub

Private Sub RegistraVariazioneUisp(ByVal db As Object, ByVal carico As Long, _
    ByVal idMeeting As Long, ByVal IdGara As Long, ByVal stato As String, ByVal motivo As String, _
    ByVal settore As String, Optional ByVal nominativo As String = "", Optional ByVal societaDesc As String = "", _
    Optional ByVal componenti As String = "")
    Dim r As Object, Gara As Object, testoGara As String
    Set Gara = db.OpenRecordset("SELECT [IdGara],[GaraNum],[Turno] FROM [GareLocalità]" & _
        " WHERE [IdGaraLocalità]=" & IdGara, ISTANTANEA)
    testoGara = "Gara Access " & IdGara
    If Not Gara.EOF Then
        testoGara = "Gara " & Nz(Gara!GaraNum.Value, "?") & " - " & Nz(Gara!IdGara.Value, "") _
            & " (turno " & Nz(Gara!Turno.Value, "?") & ")"
    End If
    Gara.Close
    Set r = db.OpenRecordset("UispIscrizioniCsv", DINAMICO)
    r.AddNew
    r!IdCarico = carico
    r!SettoreCsv = settore
    r!idMeeting = idMeeting
    r!dataCarico = Now()
    r!NormIdGara = IdGara
    r!garaCsv = testoGara
    r!stato = stato
    r!motivo = motivo
    ' rev. 19/12/2026: dati leggibili per l'elenco degli esiti.
    If Len(nominativo) > 0 Then r!CognomeCsv = nominativo
    If Len(societaDesc) > 0 Then r!SocietaCsv = societaDesc
    If Len(componenti) > 0 Then r!ComponentiCsv = componenti
    r.Update
    r.Close
End Sub

Private Sub RitiraAssentiUisp(ByVal db As Object, ByVal idMeeting As Long, ByVal carico As Long, _
    ByVal programma As String, ByVal tabella As String, ByVal chiavi As Object, _
    ByVal gruppiSospesi As Object, ByVal stati As Object, ByVal avvisi As Object, ByVal settore As String, _
    Optional ByVal atletiCsv As Object = Nothing)
    Dim r As Object, IdGara As Long, chiave As String, gruppoStaff As String, dettaglio As String
    Dim Staff As Boolean, motivo As String, applica As Boolean, origine As String
    Dim nominativo As String, societaDesc As String, componenti As String
    Staff = (tabella = "Staffette")
    origine = "CSV completo"
    If Not atletiCsv Is Nothing Then origine = "prospetto gare dell'atleta nel CSV"
    Set r = db.OpenRecordset("SELECT * FROM [" & tabella & "] WHERE [OnLine]=True" & _
        " AND [IdGaraLocalità] IN (" & programma & ")", DINAMICO)
    Do While Not r.EOF
        IdGara = CLng(r!IdGaraLocalità.Value)
        applica = True
        If Staff Then
            gruppoStaff = GruppoStaffDbUisp(r)
            chiave = gruppoStaff & "|" & MembriStaffDbUisp(r)
            dettaglio = "Staffetta società " & Nz(r!CodSocietà.Value, "") & " (" _
                & Nz(r!Sesso.Value, "") & " " & Nz(r!CategoriaStaffetta.Value, "") & "), componenti " & MembriStaffDbUisp(r)
            ' rev. 19/12/2026: nomi in chiaro per l'elenco degli esiti.
            nominativo = ""
            componenti = NominativiComponentiDb(MembriStaffDbUisp(r))
            societaDesc = DescrizioneSocietaDb(Nz(r!CodSocietà.Value, ""))
        Else
            chiave = IdGara & "|" & r!CodiceAtleta.Value
            dettaglio = "Codice atleta " & r!CodiceAtleta.Value
            nominativo = NominativoAtletaDb(Nz(r!CodiceAtleta.Value, ""), societaDesc)
            componenti = ""
            If Not atletiCsv Is Nothing Then applica = atletiCsv.Exists(Trim$(Nz(r!CodiceAtleta.Value, "")))
        End If
        If applica And Not chiavi.Exists(chiave) And Not gruppiSospesi.Exists(gruppoStaff) Then
            motivo = ""
            If StatoGaraUisp(stati, IdGara) = 2 Then motivo = "gara già iniziata o svolta"
            If Not Staff Then
                If Nz(r!GaraModificata.Value, False) Then motivo = "iscrizione modificata in Access"
            End If
            If Len(motivo) > 0 Then
                RegistraVariazioneUisp db, carico, idMeeting, IdGara, "DA VERIFICARE", _
                    dettaglio & ": assente dal CSV, ritiro non applicato (" & motivo & ").", settore, _
                    nominativo, societaDesc, componenti
            Else
                r.Delete
                SegnaSerieUisp avvisi, stati, IdGara
                RegistraVariazioneUisp db, carico, idMeeting, IdGara, "RITIRATA", dettaglio & ": assente dal " & origine & ".", settore, _
                    nominativo, societaDesc, componenti
            End If
        End If
        r.MoveNext
    Loop
    r.Close
End Sub

' rev. 19/12/2026: "Cognome Nome" dell'atleta dall'anagrafica (MeetingAtleti);
' in societaDesc restituisce la denominazione della sua società.
' Solo descrittivo: in caso di errore restituisce il codice.
Private Function NominativoAtletaDb(ByVal Codice As String, ByRef societaDesc As String) As String
    Dim v As Variant
    On Error GoTo errore
    societaDesc = ""
    NominativoAtletaDb = "Codice atleta " & Codice
    If Len(Codice) = 0 Then Exit Function
    v = DLookup("Trim(Nz([Cognome],'') & ' ' & Nz([Nome],''))", "MeetingAtleti", "[CodiceAtleta]=" & TestoSql(Codice))
    If Len(Nz(v, "")) > 0 Then NominativoAtletaDb = CStr(v)
    v = DLookup("[CodSocietà]", "MeetingAtleti", "[CodiceAtleta]=" & TestoSql(Codice))
    If Len(Nz(v, "")) > 0 Then societaDesc = DescrizioneSocietaDb(CStr(v))
    Exit Function
errore:
End Function

' rev. 19/12/2026: denominazione della società (tabella Società); se manca, il codice.
Private Function DescrizioneSocietaDb(ByVal Codice As String) As String
    Dim v As Variant
    On Error GoTo errore
    DescrizioneSocietaDb = Codice
    If Len(Codice) = 0 Then Exit Function
    v = DLookup("[Società]", "Società", "[CodSocietà]=" & TestoSql(Codice))
    If Len(Nz(v, "")) > 0 Then DescrizioneSocietaDb = CStr(v)
    Exit Function
errore:
End Function

' rev. 19/12/2026: dai codici dei componenti (separati da virgola) ai nominativi.
Private Function NominativiComponentiDb(ByVal codici As String) As String
    Dim parti As Variant, i As Long, nominativo As String, soc As String, elenco As String
    On Error GoTo errore
    NominativiComponentiDb = codici
    If Len(Trim$(codici)) = 0 Then Exit Function
    parti = Split(codici, ",")
    For i = LBound(parti) To UBound(parti)
        If Len(Trim$(parti(i))) > 0 Then
            nominativo = NominativoAtletaDb(Trim$(parti(i)), soc)
            elenco = elenco & IIf(Len(elenco) > 0, ", ", "") & Replace(nominativo, "Codice atleta ", "")
        End If
    Next i
    NominativiComponentiDb = elenco
    Exit Function
errore:
End Function

Private Function AtletiPerRitiroAggiornamentoCsv(ByVal db As Object, ByVal carico As Long, _
    ByVal fin As Boolean, ByVal indiciFin As Object, ByVal distanze As Object, _
    ByRef nota As String) As Object

    Dim pronti As Object, sospesi As Object, r As Object, valori As Collection
    Dim Codice As String, codiceGara As String, stato As String, pos As Long
    Dim Distanza As Variant, chiave As Variant, nonIdentificato As Boolean, esclusi As Long

    Set pronti = Dizionario()
    Set sospesi = Dizionario()
    Set r = db.OpenRecordset("SELECT * FROM [UispIscrizioniCsv] WHERE [IdCarico]=" & carico, ISTANTANEA)
    Do Until r.EOF
        If IsNull(r!NormStaffetta.Value) Then
            stato = CStr(Nz(r!stato.Value, ""))
            Codice = Trim$(Nz(r!NormAtleta.Value, ""))
            Select Case stato
                Case "INSERITA", "AGGIORNATA", "GIA PRESENTE"
                    If Len(Codice) > 0 Then pronti(Codice) = True
                Case "DA VERIFICARE"
                    If Len(Codice) > 0 Then sospesi(Codice) = True
                Case "SCARTATA"
                    If fin Then
                        pos = 1
                        Set valori = LeggiRecord(CStr(r!RecordCsv.Value), pos)
                        Codice = ValoreFin(valori, indiciFin, "Codice_Atleta")
                        If Len(Codice) = 0 Then
                            codiceGara = ValoreFin(valori, indiciFin, "Codice_Gara")
                            Distanza = Empty
                            If distanze.Exists(codiceGara) Then Distanza = distanze(codiceGara)
                            If IsEmpty(Distanza) Then
                                nonIdentificato = True
                            ElseIf Not CBool(Distanza(1)) Then
                                nonIdentificato = True
                            End If
                        ElseIf Len(Codice) > 16 Or Codice Like "*[!0-9]*" Then
                            nonIdentificato = True
                        End If
                    Else
                        Codice = UCase$(Trim$(Nz(r!CFAtleta.Value, "")))
                        If Len(Codice) = 0 Then
                            If Not RigaStaffettaUisp(r) Then nonIdentificato = True
                        ElseIf Not CodiceConCaratteriAmmessi(Codice, 16, "ABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789") Then
                            nonIdentificato = True
                        End If
                    End If
                    If Len(Codice) > 0 Then sospesi(Codice) = True
            End Select
        End If
        r.MoveNext
    Loop
    r.Close

    Set AtletiPerRitiroAggiornamentoCsv = pronti
    If pronti.Count = 0 Then Exit Function
    If nonIdentificato Then
        pronti.RemoveAll
        nota = "Ritiri individuali sospesi per questo carico: almeno una riga scartata " & _
            "non è riconducibile con certezza a un atleta o a una staffetta."
        Exit Function
    End If
    For Each chiave In sospesi.Keys
        If pronti.Exists(chiave) Then
            pronti.Remove chiave
            esclusi = esclusi + 1
        End If
    Next chiave
    If esclusi > 0 Then nota = "Ritiri sospesi per " & esclusi & _
        " atleti con una riga scartata o da verificare."
End Function


Private Function IscrizioneUispUguale(ByVal r As Object, ByVal riga As Object) As Boolean
    If Nz(r!Min.Value, 0) <> riga!NormMin.Value Or Nz(r!Sec.Value, 0) <> riga!NormSec.Value _
        Or Nz(r!Cent.Value, 0) <> riga!NormCent.Value Then Exit Function
    If Len(Trim$(Nz(riga!CodiceIscrizioneCsv, ""))) > 0 Then
        If StrComp(Nz(r!NumeroCartellino, ""), Trim$(riga!CodiceIscrizioneCsv), vbBinaryCompare) <> 0 Then Exit Function
    End If
    If Not AssenzaCsvUguale(r, riga) Then Exit Function
    IscrizioneUispUguale = True
End Function

Private Sub SalvaDatiOnlineUisp(ByVal r As Object, ByVal riga As Object)
    Dim cartellino As String
    cartellino = Trim$(Nz(riga!CodiceIscrizioneCsv, ""))
    If Len(cartellino) > 0 Then r!NumeroCartellino = cartellino
    SalvaAssenzaCsv r, riga
End Sub

Private Function LeggiLimiteStaffUisp(ByRef limite As Long, ByVal settore As String) As Boolean
    Dim scelta As String
    Do
        scelta = Trim$(InputBox("Indica il massimo di staffette per società, gara, sesso e categoria." & vbCrLf & _
            "Digita 0 se il limite non è noto o varia nel perimetro selezionato.", "Limite staffette " & settore, "0"))
        If Len(scelta) = 0 Then Exit Function
        If Len(scelta) <= 4 And Not (scelta Like "*[!0-9]*") Then Exit Do
        MsgBox "Indica un numero intero da 0 a 9999.", vbExclamation, "Importazione " & settore
    Loop
    limite = CLng(scelta)
    LeggiLimiteStaffUisp = True
End Function

Private Function SalvaIndividuale(ByVal db As Object, ByVal riga As Object, ByVal idMeeting As Long, _
    ByVal modo As Long, ByRef progressivo As Long, ByVal stati As Object, ByVal avvisi As Object, _
    ByRef motivo As String, ByVal fin As Boolean) As String
    Dim r As Object, filtro As String, nuovo As Boolean, IdGara As Long, uguale As Boolean
    IdGara = CLng(riga!NormIdGara.Value)
    filtro = " FROM [MeetingIscrizioni] WHERE [IdGaraLocalità]=" & IdGara _
        & " AND [CodiceAtleta]=" & TestoSql(riga!NormAtleta.Value)
    Set r = db.OpenRecordset("SELECT *" & filtro, DINAMICO)
    nuovo = r.EOF
    If Not nuovo Then
        uguale = IscrizioneUispUguale(r, riga)
        If fin Then uguale = uguale And DatiIndividualiFinUguali(r, riga)
        If modo = 1 Or uguale Then
            r.Close
            SalvaIndividuale = "GIA PRESENTE"
            Exit Function
        End If
        If Not Nz(r!OnLine.Value, False) Or Nz(r!GaraModificata.Value, False) Then
            r.Close
            motivo = "Iscrizione inserita o modificata in Access."
            SalvaIndividuale = "DA VERIFICARE"
            Exit Function
        End If
    End If
    If StatoGaraUisp(stati, IdGara) = 2 Then
        r.Close
        motivo = "Gara già iniziata o svolta. Variazione non applicata."
        SalvaIndividuale = "DA VERIFICARE"
        Exit Function
    End If
    If fin And Not nuovo Then
        If Not IsNull(riga!AssenzaCsv.Value) Then
            If Not AssenzaCsvUguale(r, riga) Then
                If CBool(riga!NormAssenza.Value) Then
                    motivo = "Assenza online dichiarata nel CSV FIN."
                Else
                    motivo = "Assenza online revocata dal CSV FIN."
                End If
            End If
        End If
    End If
    If nuovo Then
        r.AddNew
        r!IdLocalità = idMeeting
        r!IdGaraLocalità = IdGara
        r!IdGara = riga!NormGara.Value
        r!CodiceAtleta = riga!NormAtleta.Value
        progressivo = progressivo + 1
        r!Registrazione = progressivo
        r!OnLine = True
        r!EsitoGara = 2
        r!GaraValida = True
    Else
        r.Edit
    End If
    r!Min = riga!NormMin.Value
    r!Sec = riga!NormSec.Value
    r!Cent = riga!NormCent.Value
    If Not fin Then SalvaDatiOnlineUisp r, riga
    If fin Then
        SalvaAssenzaCsv r, riga
        If Not IsNull(riga!FinCartellino.Value) Then r!NumeroCartellino = riga!FinCartellino.Value
        If Not IsNull(riga!FinSessoGara.Value) Then r!SessoGaraPFin = riga!FinSessoGara.Value
    End If
    r!TempoIscrizione = Format$(riga!NormMin.Value, "00") & "." & Format$(riga!NormSec.Value, "00") _
        & "." & Format$(riga!NormCent.Value, "00")
    r.Update
    r.Close
    SegnaSerieUisp avvisi, stati, IdGara
    If nuovo Then SalvaIndividuale = "INSERITA" Else SalvaIndividuale = "AGGIORNATA"
End Function

Private Function SalvaStaffetta(ByVal db As Object, ByVal riga As Object, ByVal idMeeting As Long, _
    ByVal annoMeeting As Long, ByVal modo As Long, ByRef progressivo As Long, ByVal atleti As Object, _
    ByVal limite As Long, ByVal formazioni As Object, ByVal nGruppoCsv As Long, _
    ByVal stati As Object, ByVal avvisi As Object, ByRef motivo As String, ByVal fin As Boolean) As String
    Dim r As Object, condizione As String, gruppoStaff As String, membri As Variant, voce As Variant
    Dim i As Long, Descrizione As String, dati As Variant, nuovo As Boolean, nSoc As Long
    Dim IdGara As Long, quanti As Long, altreAssenti As Boolean, sostituisci As Boolean
    IdGara = CLng(riga!NormIdGara.Value)
    membri = Split(riga!NormComponenti.Value, ",")
    gruppoStaff = GruppoStaffCsvUisp(riga)
    condizione = " FROM [Staffette] WHERE [IdGaraLocalità]=" & IdGara _
        & " AND [CodSocietà]=" & TestoSql(riga!NormSoc.Value) _
        & " AND [Sesso]=" & TestoSql(riga!NormSesso.Value) _
        & " AND [CategoriaStaffetta]=" & TestoSql(riga!NormCategoria.Value)
    Set r = db.OpenRecordset("SELECT *" & condizione, DINAMICO)
    nuovo = True
    Do While Not r.EOF
        quanti = quanti + 1
        If Nz(r!ProgressivoSocietà.Value, 0) > nSoc Then nSoc = r!ProgressivoSocietà.Value
        If StrComp(MembriStaffDbUisp(r), riga!NormComponenti.Value, vbTextCompare) = 0 Then
            nuovo = False
            Exit Do
        End If
        If Not formazioni.Exists(gruppoStaff & "|" & MembriStaffDbUisp(r)) Then altreAssenti = True
        r.MoveNext
    Loop
    If Not nuovo Then
        If modo = 1 Or IscrizioneUispUguale(r, riga) Then
            r.Close
            SalvaStaffetta = "GIA PRESENTE"
            Exit Function
        End If
        If Not Nz(r!OnLine.Value, False) Then
            motivo = "Formazione inserita in Access."
            GoTo nonApplicata
        End If
    End If
    If StatoGaraUisp(stati, IdGara) = 2 Then
        motivo = "Gara già iniziata o svolta. Variazione non applicata."
        GoTo nonApplicata
    End If
    If nuovo And modo <> 1 Then
        If limite > 0 And nGruppoCsv > limite Then
            motivo = "Il CSV contiene più formazioni del limite indicato per questo gruppo."
            GoTo nonApplicata
        End If
        If limite = 1 And quanti = 1 And nGruppoCsv = 1 Then
            r.MoveFirst
            If Not Nz(r!OnLine.Value, False) Then
                motivo = "L'unica formazione già presente è stata inserita in Access."
                GoTo nonApplicata
            End If
            sostituisci = True
            nuovo = False
        ElseIf limite > 0 And quanti >= limite Then
            motivo = "Limite staffette raggiunto o superato. Verificare quale formazione conservare."
            GoTo nonApplicata
        ElseIf limite = 0 And altreAssenti Then
            motivo = "Limite non indicato e formazione precedente assente dal CSV. Verificare aggiunta o sostituzione."
            GoTo nonApplicata
        End If
    End If
    If nuovo Or sostituisci Then
        For Each voce In membri
            If fin Then
                SalvaAtleta db, CStr(voce), atleti(voce), True
            Else
                SalvaSoloStaffettaUisp db, CStr(voce), atleti(voce)
            End If
            AccodaSoloStaffetta db, idMeeting, CStr(voce)
        Next voce
    End If
    If nuovo Then
        r.AddNew
        r!IdLocalità = idMeeting
        r!IdGaraLocalità = IdGara
        r!CodSocietà = riga!NormSoc.Value
        r!Sesso = riga!NormSesso.Value
        r!CategoriaStaffetta = riga!NormCategoria.Value
        r!Stagione = annoMeeting
        r!ProgressivoSocietà = nSoc + 1
        progressivo = progressivo + 1
        r!Registrazione = progressivo
        r!OnLine = True
        r!EsitoGara = 2
        r!Valida = True
    Else
        r.Edit
    End If
    If nuovo Or sostituisci Then
        If sostituisci Then motivo = "Formazione sostituita. Componenti precedenti: " & MembriStaffDbUisp(r)
        For i = 0 To 3
            r.Fields("CodiceAtleta" & (i + 1)).Value = membri(i)
            dati = atleti(membri(i))
            If i > 0 Then Descrizione = Descrizione & " - "
            Descrizione = Descrizione & NomeStaffettistaUisp(dati)
        Next i
        If Len(Trim$(Replace(Descrizione, "-", ""))) > 0 Then
            r!DescStaffettone = Left$(Descrizione, 255)
            r!DescRido = Left$(Descrizione, 255)
        End If
    End If
    r!Min = riga!NormMin.Value
    r!Sec = riga!NormSec.Value
    r!Cent = riga!NormCent.Value
    If Not fin Then SalvaDatiOnlineUisp r, riga
    r.Update
    r.Close
    SegnaSerieUisp avvisi, stati, IdGara
    If nuovo Then SalvaStaffetta = "INSERITA" Else SalvaStaffetta = "AGGIORNATA"
    Exit Function
nonApplicata:
    r.Close
    SalvaStaffetta = "DA VERIFICARE"
End Function

Private Function UltimoProgressivo(ByVal db As Object, ByVal tabella As String, _
    ByVal idMeeting As Long, ByVal contatore As Long) As Long
    Dim r As Object, Registrazione As Long, sql As String
    If tabella = "Staffette" Then
        sql = "SELECT Max(S.[Registrazione]) AS Ultimo FROM [Staffette] AS S" & _
            " INNER JOIN [GareLocalità] AS G ON S.[IdGaraLocalità]=G.[IdGaraLocalità]" & _
            " WHERE G.[IdLocalità]=" & idMeeting
    Else
        sql = "SELECT Max([Registrazione]) AS Ultimo FROM [MeetingIscrizioni] WHERE [IdLocalità]=" & idMeeting
    End If
    Set r = db.OpenRecordset(sql, ISTANTANEA)
    Registrazione = Nz(r!ultimo, 0)
    r.Close
    If Registrazione > contatore Then contatore = Registrazione
    UltimoProgressivo = contatore
End Function
Private Function EsisteMascheraEsitoUisp() As Boolean
    Dim oggetto As Object
    For Each oggetto In CurrentProject.AllForms
        If StrComp(oggetto.Name, FORM_ESITO_UISP, vbTextCompare) = 0 Then
            EsisteMascheraEsitoUisp = True
            Exit Function
        End If
    Next oggetto
End Function
Private Function MostraEsitoImportazioneUisp(ByVal carico As Long, ByVal Riepilogo As String, _
    ByVal confermaConsentita As Boolean, ByVal soloScarti As Boolean) As Boolean
    On Error GoTo errore
    caricoEsitoUisp = carico
    testoEsitoUisp = Riepilogo
    esitoUispDaConfermare = confermaConsentita
    esitoUispSoloScarti = soloScarti
    esitoUispConfermato = False
    esitoUispPronto = False
    DoCmd.OpenForm FORM_ESITO_UISP, acNormal, , , , acDialog
    MostraEsitoImportazioneUisp = esitoUispConfermato
    caricoEsitoUisp = 0
    testoEsitoUisp = ""
    esitoUispDaConfermare = False
    esitoUispPronto = False
    Exit Function
errore:
    caricoEsitoUisp = 0
    testoEsitoUisp = ""
    esitoUispDaConfermare = False
    esitoUispPronto = False
    MsgBox Riepilogo & vbCrLf & vbCrLf & "Maschera di dettaglio non disponibile. " & Err.Description, _
        vbExclamation, "Carico iscrizioni CSV"
End Function

Public Function UispEsitoCarica() As Boolean
    Dim frm As Access.Form
    On Error GoTo errore
    Set frm = Forms(FORM_ESITO_UISP)
    If Len(Nz(frm.RecordSource, "")) > 0 Then _
        Err.Raise 5, , "La maschera di verifica deve essere priva di origine record."
    ' Consente la scelta nella lista non associata anche sulle maschere già installate.
    frm.Caption = "Carico iscrizioni CSV"
    frm.AllowEdits = True
    frm!txtEsito = testoEsitoUisp
    frm!cmdConferma.Visible = esitoUispDaConfermare
    If esitoUispDaConfermare Then frm!cmdChiudi.Caption = "Annulla"
    frm!cmdScarti.Caption = "Segnalazioni"
    frm!cmdScarti.Enabled = (caricoEsitoUisp > 0)
    frm!cmdTutte.Enabled = (caricoEsitoUisp > 0)
    CaricaElencoEsitoUisp frm, esitoUispSoloScarti
    esitoUispPronto = True
    UispEsitoCarica = True
    Exit Function
errore:
    esitoUispPronto = False
    MsgBox "Impossibile inizializzare il dettaglio. " & Err.Description, vbExclamation, "Carico iscrizioni CSV"
    On Error Resume Next
    frm!cmdConferma.Visible = False
End Function

Public Function UispEsitoFiltra(ByVal soloScarti As Long) As Boolean
    On Error GoTo errore
    CaricaElencoEsitoUisp Forms(FORM_ESITO_UISP), (soloScarti = 1)
    UispEsitoFiltra = True
    Exit Function
errore:
    MsgBox "Impossibile caricare l'elenco. " & Err.Description, vbExclamation, "Carico iscrizioni CSV"
End Function

Private Sub CaricaElencoEsitoUisp(ByVal frm As Access.Form, ByVal soloScarti As Boolean)
    Dim sql As String, db As Object, rs As Object, primaRiga As Variant
    frm!txtMotivo = Null
    frm!lstRighe.Value = Null
    If caricoEsitoUisp = 0 Then Exit Sub
    ' rev. 19/12/2026 (richiesta Fabio): colonne parlanti per riconoscere
    ' subito atleta (o staffetta con i componenti), società e gara.
    ' Per la gara FIN il codice del portale viene tradotto con
    ' Distanze.Descrizione; se non si trova (UISP) resta il testo del CSV.
    sql = "SELECT U.[IdRiga],U.[RigaCsv] AS [Riga]," & _
        " IIf(Len(Trim(Nz(U.[CognomeCsv],'') & ' ' & Nz(U.[NomeCsv],'')))>0," & _
        " Trim(Nz(U.[CognomeCsv],'') & ' ' & Nz(U.[NomeCsv],''))," & _
        " IIf(Len(Nz(U.[ComponentiCsv],''))>0,'Staffetta: ' & Left(U.[ComponentiCsv],150),'')) AS [Atleta / staffetta]," & _
        " Left(Nz(U.[SocietaCsv],''),80) AS [Società]," & _
        " Nz((SELECT First(D.[Descrizione]) FROM [Distanze] AS D WHERE D.[CodiceFin]=Left(U.[GaraCsv],50))," & _
        " Left(Nz(U.[GaraCsv],''),120)) AS [Gara]," & _
        " U.[Stato]," & _
        " Left(Nz(U.[Motivo],''),250) AS [Motivo]" & _
        " FROM [UispIscrizioniCsv] AS U WHERE U.[IdCarico]=" & caricoEsitoUisp
    If soloScarti Then sql = sql & " AND U.[Stato] IN ('SCARTATA','DA VERIFICARE','AVVISO SERIE')"
    sql = sql & " ORDER BY IIf(U.[RigaCsv] Is Null,1,0),U.[RigaCsv],U.[IdRiga]"

    ' Esegue la query anche via DAO per intercettare errori che la lista può mostrare come vuoto.
    Set db = CurrentDb
    Set rs = db.OpenRecordset(sql, ISTANTANEA)
    primaRiga = Null
    If Not rs.EOF Then primaRiga = rs!idRiga.Value
    rs.Close
    ' Colonne impostate qui, così non serve modificare la maschera:
    ' IdRiga nascosta; larghezze in twip (totale = larghezza della lista, 11200).
    frm!lstRighe.ColumnCount = 7
    frm!lstRighe.ColumnHeads = True
    frm!lstRighe.ColumnWidths = "0;550;2600;2300;1900;1450;2350"
    frm!lstRighe.RowSource = sql
    frm!lstRighe.Requery

    If IsNull(primaRiga) Then
        If soloScarti Then
            frm!txtMotivo = "Nessuna segnalazione per questo carico."
        Else
            frm!txtMotivo = "Nessuna riga disponibile per questo carico."
        End If
    Else
        frm!lstRighe.Value = primaRiga
        Call UispEsitoLeggiRiga
    End If
End Sub

Public Function UispEsitoLeggiRiga() As Boolean
    Dim frm As Access.Form, db As Object, rs As Object
    On Error GoTo errore
    Set frm = Forms(FORM_ESITO_UISP)
    frm!txtMotivo = Null
    If IsNull(frm!lstRighe.Value) Then Exit Function
    Set db = CurrentDb
    Set rs = db.OpenRecordset("SELECT [CognomeCsv],[NomeCsv],[SocietaCsv],[ComponentiCsv],[GaraCsv],[RigaCsv],[Motivo]" & _
        " FROM [UispIscrizioniCsv] WHERE [IdCarico]=" & caricoEsitoUisp & _
        " AND [IdRiga]=" & CLng(frm!lstRighe.Value), ISTANTANEA)
    If Not rs.EOF Then
        ' rev. 19/12/2026: dettaglio completo (riga, atleta o componenti, società, gara, motivo).
        frm!txtMotivo = TestoDettaglioScarto(rs)
    End If
    rs.Close
    UispEsitoLeggiRiga = True
    Exit Function
errore:
    MsgBox "Impossibile leggere il motivo della riga. " & Err.Description, vbExclamation, "Carico iscrizioni CSV"
End Function

' rev. 19/12/2026: testo del riquadro di dettaglio di uno scarto.
Private Function TestoDettaglioScarto(ByVal rs As Object) As String
    Dim t As String, nominativo As String, Descgara As Variant
    nominativo = Trim$(Nz(rs!CognomeCsv.Value, "") & " " & Nz(rs!NomeCsv.Value, ""))
    If Not IsNull(rs!RigaCsv.Value) Then t = "Riga CSV " & rs!RigaCsv.Value & "   "
    If Len(nominativo) > 0 Then
        t = t & "Atleta: " & nominativo
    ElseIf Len(Nz(rs!ComponentiCsv.Value, "")) > 0 Then
        t = t & "Staffetta: " & rs!ComponentiCsv.Value
    End If
    If Len(Nz(rs!SocietaCsv.Value, "")) > 0 Then t = t & "   Società: " & rs!SocietaCsv.Value
    If Len(Nz(rs!garaCsv.Value, "")) > 0 Then
        Descgara = DLookup("[Descrizione]", "Distanze", "[CodiceFin]=" & TestoSql(Left$(rs!garaCsv.Value, 50)))
        t = t & "   Gara: " & Nz(Descgara, rs!garaCsv.Value)
        If Not IsNull(Descgara) Then t = t & " (" & rs!garaCsv.Value & ")"
    End If
    TestoDettaglioScarto = Trim$(t) & vbCrLf & Nz(rs!motivo.Value, "")
End Function

Public Function UispEsitoConferma() As Boolean
    If Not esitoUispPronto Or Not esitoUispDaConfermare Then Exit Function
    esitoUispConfermato = True
    UispEsitoConferma = UispEsitoChiudi()
    If Not UispEsitoConferma Then esitoUispConfermato = False
End Function

Public Function UispEsitoChiudi() As Boolean
    On Error GoTo errore
    DoCmd.Close acForm, FORM_ESITO_UISP, acSaveNo
    UispEsitoChiudi = True
    Exit Function
errore:
    MsgBox "Impossibile chiudere la maschera. " & Err.Description, vbExclamation, "Carico iscrizioni CSV"
End Function

Private Function RiepilogoRigheUisp(ByVal carico As Long) As String
    Dim filtro As String
    filtro = "[IdCarico]=" & carico & " AND [Stato]="
    RiepilogoRigheUisp = "Inserite: " & DCount("*", "UispIscrizioniCsv", filtro & "'INSERITA'") _
        & "   Aggiornate: " & DCount("*", "UispIscrizioniCsv", filtro & "'AGGIORNATA'") _
        & "   Già presenti: " & DCount("*", "UispIscrizioniCsv", filtro & "'GIA PRESENTE'") _
        & "   Ritirate: " & DCount("*", "UispIscrizioniCsv", filtro & "'RITIRATA'") & vbCrLf _
        & "Scarti: " & DCount("*", "UispIscrizioniCsv", filtro & "'SCARTATA'") _
        & "   Da verificare: " & DCount("*", "UispIscrizioniCsv", filtro & "'DA VERIFICARE'") _
        & "   Gare con avviso serie: " & DCount("*", "UispIscrizioniCsv", filtro & "'AVVISO SERIE'") & vbCrLf _
        & "Pronte da scrivere: " & DCount("*", "UispIscrizioniCsv", filtro & "'PRONTA'") _
        & "   Grezze: " & DCount("*", "UispIscrizioniCsv", filtro & "'GREZZA'") _
        & "   Escluse: " & DCount("*", "UispIscrizioniCsv", filtro & "'ESCLUSA'")
End Function

Private Function ContaSegnalazioniUisp(ByVal carico As Long) As Long
    ContaSegnalazioniUisp = DCount("*", "UispIscrizioniCsv", "[IdCarico]=" & carico & _
        " AND [Stato] IN ('SCARTATA','DA VERIFICARE','AVVISO SERIE')")
End Function

Public Function UispApriUltimoCarico() As Boolean
    UispApriUltimoCarico = ApriUltimoCaricoCsv()
End Function

Public Function ApriUltimoCaricoCsv() As Boolean
    Dim carico As Long, idMeeting As Long, db As Object, tabella As Object, settore As String, filtro As String
    On Error GoTo errore
    settore = UCase$(Trim$(Nz(Forms!inizio!Comitato, "")))
    If settore <> "FIN" And settore <> "UISP" Then Exit Function
    If Not EsisteMascheraEsitoUisp() Then Err.Raise 5, , "La maschera esiti del carico deve essere installata nel front-end."
    idMeeting = CLng(Nz(Forms!ImpostaLocalitàMeeting!CercaLocalità, 0))
    If idMeeting <= 0 Then Err.Raise 5, , "Seleziona una manifestazione."
    Set db = CurrentDb
    For Each tabella In db.TableDefs
        If StrComp(tabella.Name, TABELLA_CARICHI, vbTextCompare) = 0 Then
            CompletaAppoggioFin db, tabella
            filtro = "[IdMeeting]=" & idMeeting & " AND Nz([SettoreCsv],'UISP')=" & TestoSql(settore)
            carico = Nz(DMax("[IdCarico]", TABELLA_CARICHI, filtro), 0)
            Exit For
        End If
    Next tabella
    If carico = 0 Then
        MsgBox "Nessun carico " & settore & " per la manifestazione selezionata.", vbInformation, "Ultimo carico"
        Exit Function
    End If
    Call MostraEsitoImportazioneUisp(carico, "Ultimo carico " & settore & " " & carico & vbCrLf _
        & RiepilogoRigheUisp(carico), False, (ContaSegnalazioniUisp(carico) > 0))
    ApriUltimoCaricoCsv = True
    Exit Function
errore:
    RegistraEvento "modImportIscrizioniUISP.ApriUltimoCaricoCsv", "Errore " & Err.Number & ": " & Err.Description   ' rev. 18/12/2026
    MsgBox Err.Description, vbExclamation, "Ultimo carico"
End Function


Private Function AssenzaCsvUguale(ByVal iscrizione As Object, ByVal riga As Object) As Boolean
    AssenzaCsvUguale = True
    If Not IsNull(riga!AssenzaCsv.Value) Then _
        AssenzaCsvUguale = (CBool(Nz(iscrizione!AssenzaOnLine.Value, False)) = CBool(riga!NormAssenza.Value))
End Function

Private Sub SalvaAssenzaCsv(ByVal iscrizione As Object, ByVal riga As Object)
    If Not IsNull(riga!AssenzaCsv.Value) Then iscrizione!AssenzaOnLine = CBool(riga!NormAssenza.Value)
End Sub

Public Function IscrizioniFinCsv(ByVal Percorso As String) As Boolean
    Dim csv As String, pos As Long, Intestazione As Collection
    If LCase$(Right$(Percorso, 4)) <> ".csv" Then Exit Function
    csv = LeggiUtf8(Percorso)
    pos = 1
    Set Intestazione = LeggiRecord(csv, pos)
    IscrizioniFinCsv = contiene(Intestazione, "Tipo_Atleta") _
        Or (contiene(Intestazione, "Codice_Gara") And contiene(Intestazione, "Denominazione_Societa") _
        And contiene(Intestazione, "Progressivo_Squadra_Staffetta"))
End Function

Private Function IndiciCsvFin(ByVal Intestazione As Collection) As Object
    Dim indici As Object, nomi As Variant, Nome As Variant, i As Long, prefisso As String
    Set indici = Dizionario()
    nomi = Array("Tipo_Atleta", "Sesso_Atleta", "Codice_Gara", "Codice_Atleta", _
        "Cognome_Atleta", "Nome_Atleta", "Data_Nascita_Atleta", "Codice_Societa", _
        "Denominazione_Societa", "Comitato_Societa", "Tempo_Iscrizione", _
        "Sesso_Gara_Programma", "Numero_Cartellino", "Progressivo_Squadra_Staffetta")
    For Each Nome In nomi
        AggiungiIndiceFin indici, Intestazione, CStr(Nome)
    Next Nome
    For i = 1 To 4
        prefisso = CStr(i) & "_"
        For Each Nome In Array("Codice_Alteta_Staff", "Cognome_Atleta_Staff", "Nome_Atleta_Staff", _
            "Sesso_Atleta_Staff", "DataNascita_Atleta_Staff")
            AggiungiIndiceFin indici, Intestazione, prefisso & Nome
        Next Nome
    Next i
    indici.Add "AssenzaGara_Atleta", IndiceCampo(Intestazione, "AssenzaGara_Atleta")
    Set IndiciCsvFin = indici
End Function

Private Sub AggiungiIndiceFin(ByVal indici As Object, ByVal Intestazione As Collection, ByVal Nome As String)
    Dim i As Long
    i = IndiceCampo(Intestazione, Nome)
    If i = 0 And InStr(Nome, "Alteta") > 0 Then _
        i = IndiceCampo(Intestazione, Replace(Nome, "Alteta", "Atleta"))
    If i = 0 Then Err.Raise 5, , "Intestazione FIN mancante: " & Nome
    indici.Add Nome, i
End Sub

Private Function ValoreFin(ByVal riga As Collection, ByVal indici As Object, ByVal Nome As String) As String
    ValoreFin = Trim$(riga(CLng(indici(Nome))))
End Function

' rev. 19/12/2026: copia nei campi descrittivi della tabella dei carichi
' cognome, nome, società e, per le staffette, i nominativi dei componenti.
' Servono solo a rendere leggibile l'elenco degli scarti nella maschera
' degli esiti. Un errore qui non deve mai bloccare il carico.
Private Sub DatiLeggibiliFin(ByVal rs As Object, ByVal valori As Collection, ByVal indici As Object)
    Dim i As Long, prefisso As String, nominativo As String, elenco As String
    On Error Resume Next
    If Len(ValoreFin(valori, indici, "Cognome_Atleta")) > 0 Then rs!CognomeCsv = ValoreFin(valori, indici, "Cognome_Atleta")
    If Len(ValoreFin(valori, indici, "Nome_Atleta")) > 0 Then rs!NomeCsv = ValoreFin(valori, indici, "Nome_Atleta")
    If Len(ValoreFin(valori, indici, "Denominazione_Societa")) > 0 Then _
        rs!SocietaCsv = ValoreFin(valori, indici, "Denominazione_Societa")
    For i = 1 To 4
        prefisso = CStr(i) & "_"
        nominativo = Trim$(ValoreFin(valori, indici, prefisso & "Cognome_Atleta_Staff") & " " & _
            ValoreFin(valori, indici, prefisso & "Nome_Atleta_Staff"))
        If Len(nominativo) > 0 Then elenco = elenco & IIf(Len(elenco) > 0, ", ", "") & nominativo
    Next i
    If Len(elenco) > 0 Then rs!ComponentiCsv = elenco
    On Error GoTo 0
End Sub

Private Function LeggiDistanzeFin(ByVal db As Object) As Object
    Dim r As Object, codici As Object, Codice As String
    Set codici = Dizionario()
    Set r = db.OpenRecordset("SELECT [CodiceFin],[IdGara],[Staffetta] FROM [Distanze] WHERE [CodiceFin] Is Not Null", ISTANTANEA)
    Do Until r.EOF
        Codice = Trim$(r!CodiceFin.Value)
        If codici.Exists(Codice) Then
            codici(Codice) = Empty
        Else
            codici.Add Codice, Array(CStr(r!IdGara.Value), CBool(r!Staffetta.Value))
        End If
        r.MoveNext
    Loop
    r.Close
    Set LeggiDistanzeFin = codici
End Function

Private Sub NormalizzaPassataFin(ByVal rs As Object, ByVal Staff As Boolean, ByVal indici As Object, _
    ByVal Societa As Object, ByVal atleti As Object, ByVal regioni As Object, ByVal distanze As Object, _
    ByVal classi As Object, ByVal categorie As Object, ByVal gare As Object, ByVal tutteGare As Object, _
    ByVal iscrizioni As Object, ByVal annoMeeting As Long, ByRef numeroRiga As Long)
    Dim riga As Collection, pos As Long, Gruppo As Variant, Codice As String
    numeroRiga = 0
    If rs.EOF And rs.BOF Then Exit Sub
    rs.MoveFirst
    Do Until rs.EOF
        If rs!stato = "GREZZA" Then
            pos = 1
            Set riga = LeggiRecord(CStr(rs!RecordCsv.Value), pos)
            Codice = ValoreFin(riga, indici, "Codice_Gara")
            Gruppo = Empty
            If distanze.Exists(Codice) Then Gruppo = distanze(Codice)
            If IsEmpty(Gruppo) Then
                rs.Edit
                rs!stato = "SCARTATA"
                rs!motivo = "Codice gara FIN sconosciuto o ambiguo in Distanze: " & Codice
                rs.Update
            ElseIf CBool(Gruppo(1)) = Staff Then
                numeroRiga = CLng(rs!RigaCsv.Value)
                NormalizzaRigaFin rs, riga, indici, Staff, CStr(Gruppo(0)), Societa, atleti, regioni, _
                    classi, categorie, gare, tutteGare, iscrizioni, annoMeeting
            End If
        End If
        rs.MoveNext
    Loop
End Sub

Private Sub NormalizzaRigaFin(ByVal rs As Object, ByVal riga As Collection, ByVal indici As Object, _
    ByVal Staff As Boolean, ByVal Gara As String, ByVal Societa As Object, ByVal atleti As Object, _
    ByVal regioni As Object, ByVal classi As Object, ByVal categorie As Object, ByVal gare As Object, _
    ByVal tutteGare As Object, ByVal iscrizioni As Object, ByVal annoMeeting As Long)
    Dim club As String, nomClub As String, Reg As String, Tipo As String, Categoria As String
    Dim Atleta As String, Sesso As String, SessoGara As String, cartellino As String, chiave As String
    Dim progressivo As String, prefisso As String, Tempo As Variant, g As Variant, dati As Variant, membro As Variant
    Dim componenti(0 To 3) As String, anagrafiche As Object, i As Long, eta As Long, femmine As Long
    Dim Numero As Long, motivo As String, assenza As Variant
    On Error GoTo anomalia
    club = ValoreFin(riga, indici, "Codice_Societa")
    ControllaCodiceNumericoFin club, 9, "Codice società"
    nomClub = UCase$(ValoreFin(riga, indici, "Denominazione_Societa"))
    If Len(nomClub) = 0 Or Len(nomClub) > 60 Then Scarta "Denominazione società mancante o troppo lunga."
    Reg = ValoreFin(riga, indici, "Comitato_Societa")
    If Not regioni.Exists(Reg) Then Scarta "Comitato società non riconosciuto: " & Reg
    Reg = regioni(Reg)
    If Len(Reg) = 0 Then Scarta "Comitato società con corrispondenza ambigua."
    If Societa.Exists(club) Then
        dati = Societa(club)
        If StrComp(dati(0), nomClub, vbTextCompare) <> 0 Or dati(1) <> Reg Then Scarta "Dati discordanti per lo stesso codice società."
    End If
    Tipo = UCase$(ValoreFin(riga, indici, "Tipo_Atleta"))
    If Tipo <> "A" And Tipo <> "M" Then Scarta "Tipo atleta FIN mancante o non riconosciuto."
    Tempo = TempoFin(ValoreFin(riga, indici, "Tempo_Iscrizione"))
    SessoGara = SessoProgrammaFin(ValoreFin(riga, indici, "Sesso_Gara_Programma"))
    progressivo = ValoreFin(riga, indici, "Progressivo_Squadra_Staffetta")
    Atleta = ValoreFin(riga, indici, "Codice_Atleta")
    Set anagrafiche = Dizionario()
    If Staff Then
        If Len(Atleta) > 0 Then Scarta "Riga staffetta con codice atleta individuale."
        If Len(progressivo) > 0 Then ControllaCodiceNumericoFin progressivo, 5, "Progressivo squadra"
        For i = 0 To 3
            prefisso = CStr(i + 1) & "_"
            componenti(i) = ValoreFin(riga, indici, prefisso & "Codice_Alteta_Staff")
            If anagrafiche.Exists(componenti(i)) Then Scarta "Componente ripetuto nella stessa formazione."
            dati = AnagraficaFin(componenti(i), _
                ValoreFin(riga, indici, prefisso & "Cognome_Atleta_Staff"), _
                ValoreFin(riga, indici, prefisso & "Nome_Atleta_Staff"), _
                ValoreFin(riga, indici, prefisso & "Sesso_Atleta_Staff"), _
                ValoreFin(riga, indici, prefisso & "DataNascita_Atleta_Staff"), _
                club, Reg, Tipo, classi)
            VerificaAnagraficaFin atleti, componenti(i), dati
            anagrafiche.Add componenti(i), dati
            If dati(2) = "F" Then femmine = femmine + 1
            eta = eta + annoMeeting - Year(dati(3))
        Next i
        Select Case femmine
            Case 0: Sesso = "M"
            Case 4: Sesso = "F"
            Case Else: Sesso = "Z"
        End Select
        If Len(SessoGara) > 0 And SessoGara <> Sesso Then Scarta "Sesso dei componenti incoerente con il programma FIN."
        Categoria = CStr(Nz(catStaffetta(CInt(eta)), ""))
        If Not categorie.Exists(Categoria) Then Scarta "Fascia della staffetta FIN non configurata per età totale " & eta & "."
    Else
        If Len(progressivo) > 0 Then Scarta "Progressivo squadra presente su una gara individuale."
        dati = AnagraficaFin(Atleta, ValoreFin(riga, indici, "Cognome_Atleta"), _
            ValoreFin(riga, indici, "Nome_Atleta"), ValoreFin(riga, indici, "Sesso_Atleta"), _
            ValoreFin(riga, indici, "Data_Nascita_Atleta"), club, Reg, Tipo, classi)
        VerificaAnagraficaFin atleti, Atleta, dati
        anagrafiche.Add Atleta, dati
        Sesso = dati(2)
        Categoria = dati(7)
        If Len(SessoGara) > 0 And SessoGara <> "Z" And SessoGara <> Sesso Then _
            Scarta "Sesso atleta incoerente con il programma FIN."
        If CLng(indici("AssenzaGara_Atleta")) > 0 Then _
            assenza = LeggiAssenzaFin(ValoreFin(riga, indici, "AssenzaGara_Atleta"))
        cartellino = ValoreFin(riga, indici, "Numero_Cartellino")
        If Len(cartellino) > 0 And cartellino <> "0" Then
            ControllaCodiceNumericoFin cartellino, 10, "Numero cartellino"
            If CDbl(cartellino) > 2147483647# Then Scarta "Numero cartellino oltre il limite previsto."
        End If
    End If
    g = RisolviGara(gare, Gara, Sesso, Categoria, True)
    If IsEmpty(g) Then
        If Not tutteGare Is Nothing Then
            g = RisolviGara(tutteGare, Gara, Sesso, Categoria, True)
            If Not IsEmpty(g) Then
                rs.Edit
                rs!stato = "ESCLUSA"
                rs!motivo = "Gara prevista in un altro turno."
                rs.Update
                Exit Sub
            End If
        End If
        Scarta "Gara FIN assente o incompatibile con sesso e categoria nel programma: " & Gara
    End If
    If Staff Then
        chiave = g(0) & "|" & club & "|" & Join(componenti, ",")
    Else
        chiave = g(0) & "|" & Atleta
    End If
    If iscrizioni.Exists(chiave) Then Scarta "Iscrizione ripetuta nel CSV (prima riga " & iscrizioni(chiave) & ")."
    rs.Edit
    rs!NormSoc = club
    rs!NormRegione = Reg
    rs!NormGara = Gara
    rs!NormIdGara = g(0)
    rs!NormSesso = Sesso
    rs!NormCategoria = Categoria
    rs!NormTipo = Tipo
    rs!NormMin = Tempo(0)
    rs!NormSec = Tempo(1)
    rs!NormCent = Tempo(2)
    If Staff Then
        rs!NormStaffetta = 1
        rs!NormComponenti = Join(componenti, ",")
    Else
        rs!NormAtleta = Atleta
        rs!NormData = dati(3)
        If Len(SessoGara) > 0 Then rs!FinSessoGara = Replace(SessoGara, "Z", "X")
        If Len(cartellino) > 0 Then rs!FinCartellino = cartellino
        If Not IsEmpty(assenza) Then
            rs!NormAssenza = CBool(assenza)
            rs!AssenzaCsv = ValoreFin(riga, indici, "AssenzaGara_Atleta")
        End If
    End If
    rs!stato = "PRONTA"
    rs.Update
    iscrizioni.Add chiave, CLng(rs!RigaCsv.Value)
    If Not Societa.Exists(club) Then Societa.Add club, Array(nomClub, Reg)
    For Each membro In anagrafiche.Keys
        If Not atleti.Exists(membro) Then atleti.Add membro, anagrafiche(membro)
    Next membro
    Exit Sub
anomalia:
    Numero = Err.Number
    motivo = Err.Description
    If Numero <> ERRORE_RIGA Then Err.Raise Numero, , motivo
    rs.Edit
    rs!stato = "SCARTATA"
    rs!motivo = motivo
    rs.Update
End Sub

Private Function AnagraficaFin(ByVal Codice As String, ByVal Cognome As String, ByVal Nome As String, _
    ByVal sessoCsv As String, ByVal dataCsv As String, ByVal club As String, ByVal Reg As String, _
    ByVal Tipo As String, ByVal classi As Object) As Variant
    Dim nascita As Date, Sesso As String, chiave As String, classe As Variant
    ControllaCodiceNumericoFin Codice, 16, "Codice atleta"
    If Len(Cognome) = 0 Or Len(Nome) = 0 Or Len(Cognome) > 40 Or Len(Nome) > 40 _
        Or Len(Cognome & " " & Nome) > 50 Then Scarta "Nome o cognome mancante o troppo lungo."
    Sesso = SessoAtleta(sessoCsv)
    If Not dataCsv Like "########" Then Scarta "Data di nascita FIN attesa in formato aaaammgg."
    nascita = DataNascitaCsv(Right$(dataCsv, 2) & "/" & mID$(dataCsv, 5, 2) & "/" & Left$(dataCsv, 4))
    chiave = ChiaveCategoria(Tipo, Sesso, Year(nascita))
    If Not classi.Exists(chiave) Then Scarta "Categoria Access mancante per tipo " & Tipo & ", sesso " & Sesso & " e anno " & Year(nascita) & "."
    classe = classi(chiave)
    AnagraficaFin = Array(StrConv(Cognome, vbProperCase), StrConv(Nome, vbProperCase), Sesso, _
        nascita, club, Reg, Tipo, classe(0))
End Function

Private Sub VerificaAnagraficaFin(ByVal atleti As Object, ByVal Codice As String, ByVal dati As Variant)
    Dim nota As Variant, i As Long
    If Not atleti.Exists(Codice) Then Exit Sub
    nota = atleti(Codice)
    For i = 0 To 6
        If i < 2 Then
            If StrComp(CStr(nota(i)), CStr(dati(i)), vbTextCompare) <> 0 Then _
                Scarta "Nome o cognome discordante per il codice atleta FIN: " & Codice
        ElseIf nota(i) <> dati(i) Then
            Scarta "Dati discordanti per lo stesso codice atleta FIN: " & Codice
        End If
    Next i
End Sub

Private Sub ControllaCodiceNumericoFin(ByVal Codice As String, ByVal limite As Long, ByVal Nome As String)
    If Len(Codice) = 0 Or Len(Codice) > limite Or Codice Like "*[!0-9]*" Then Scarta Nome & " mancante o non valido."
    If Replace(Codice, "0", "") = "" Then Scarta Nome & " non valido."
End Sub

Private Function SessoProgrammaFin(ByVal Sesso As String) As String
    Select Case UCase$(Sesso)
        Case "": Exit Function
        Case "X", "Z": SessoProgrammaFin = "Z"
        Case "M", "F": SessoProgrammaFin = UCase$(Sesso)
        Case Else: Scarta "Sesso gara FIN non valido."
    End Select
End Function

Private Function TempoFin(ByVal Tempo As String) As Variant
    If Tempo = "" Or Tempo = "999999" Then
        TempoFin = Array(0, 0, 0)
        Exit Function
    End If
    If Not Tempo Like "##[0-5]###" Then Scarta "Tempo FIN non valido. Formato atteso mmsscc."
    TempoFin = Array(CLng(Left$(Tempo, 2)), CLng(mID$(Tempo, 3, 2)), CLng(Right$(Tempo, 2)))
End Function

Private Function LeggiAssenzaFin(ByVal testo As String) As Variant
    Select Case UCase$(Trim$(testo))
        Case "": Exit Function
        Case "N": LeggiAssenzaFin = False
        Case "S": LeggiAssenzaFin = True
        Case Else: Scarta "Valore non riconosciuto in AssenzaGara_Atleta: " & testo
    End Select
End Function

Private Function DatiIndividualiFinUguali(ByVal r As Object, ByVal riga As Object) As Boolean
    If Not IsNull(riga!FinCartellino.Value) Then
        If CStr(Nz(r!NumeroCartellino.Value, "")) <> CStr(riga!FinCartellino.Value) Then Exit Function
    End If
    If Not IsNull(riga!FinSessoGara.Value) Then
        If Nz(r!SessoGaraPFin.Value, "") <> riga!FinSessoGara.Value Then Exit Function
    End If
    DatiIndividualiFinUguali = True
End Function
