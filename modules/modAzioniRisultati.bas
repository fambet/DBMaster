Attribute VB_Name = "modAzioniRisultati"
Option Compare Database
Option Explicit
' =============================================================================
' modAzioniRisultati   (DBMaster, creato il 27/12/2026 dal modulo omonimo di
' DBMeeting, collaudato il 21/12/2026)
'
' SCOPO
'   Le azioni della barra di stampa, UGUALE nelle due maschere di inserimento
'   dei risultati e uguale a quella di DBMeeting (richiesta di Fabio):
'     - RisultatiConRegistrazione  (gare individuali)
'     - StaffetteRisultati         (staffette)
'
'   La barra (nel piede delle due maschere) ha gli stessi controlli, con gli
'   stessi nomi:
'     risultatiWeb       casella  "Risultati web": dopo l'elaborazione pubblica online
'     stampa             pulsante "Stampa risultati"
'     StampaPremiazioni  pulsante "Premiazioni" (anteprima dei soli premiati)
'     BatterieOnline     pulsante "Batterie online": pubblica come PROVVISORIE
'                        le batterie gia' disputate della gara aperta
'
' SCELTE DI FABIO (le stesse di DBMeeting)
'   - Sono stampe veloci: SENZA intestazione e senza salto pagina tra i sessi.
'     Per stampe curate si usa il menu Stampa risultati.
'   - I passaggi si stampano (e si pubblicano) SEMPRE: se ci sono, compaiono.
'   - "Premiazioni" mostra solo i premiati, ma la gara deve essere elaborata:
'     se non risulta stampata (GareLocalità.Stampato = No) prima esegue
'     l'elaborazione completa, con la pubblicazione online se la casella
'     Risultati web e' spuntata, senza l'anteprima dei risultati completi.
'
' GARA "STAMPATA"
'   La segnano gia' Nuoto.StampaRisultati e Nuoto.StampaRisultatiStaffetta
'   (query QAggFlagStampato). Il segno torna a No da solo quando si modifica un
'   risultato nelle maschere (QCmdResetRistampa) o quando DBCrono trasferisce
'   nuovi tempi: allora Premiazioni rielabora.
'
' COME E' FATTO
'   Ogni pulsante delle maschere chiama UNA procedura di questo modulo
'   passandole la maschera (Me). L'elaborazione segue lo stesso ordine del menu
'   Stampa risultati: gara in StampaRisultati, punti tabellari, classifica,
'   coefficienti, record, azzeramento dei punti oltre i limiti, stampa, web.
'   StampaRisultati va scritta PRIMA di tutto: le query dei punti lavorano
'   sulle gare elencate li'.
'
' DIFFERENZE DA DBMEETING (dati e regole dei master)
'   - assente = EsitoGara 2 (in DBMeeting 4);
'   - coefficienti punti, record di manifestazione e limiti di punteggio sono
'     quelli di DBMaster;
'   - ReportRisultati legge direttamente le gare di StampaRisultati (niente
'     tabella AppoggioStampaRisultati) e vale anche per le staffette: per questo
'     la stampa dalla maschera staffette ora mostra anche i passaggi (il
'     vecchio pulsante usava ReportStaffetteRisultati, che non li ha);
'   - premiazioni, passaggi e tipo di stampa si comunicano al report con le
'     variabili globali di Nuoto (Premiazioni, StampaPassaggi,
'     flgStampaClGruppiCat).
'
' NOTE
'   - I report si aprono in anteprima; la maschera resta aperta.
'   - Nessun riferimento a librerie: recordset ADO creati con CreateObject.
'   - Errori: GestisciErrore (modErrori), con il nome della procedura.
' =============================================================================

' Numero di premiati nelle stampe delle premiazioni (come in DBMeeting).
Private Const NUMERO_PREMIATI As Integer = 3
' Passaggi sempre compresi nella stampa e nella pubblicazione (1 = si').
Private Const CON_PASSAGGI As Integer = 1
' Codice di EsitoGara per gli assenti: in DBMaster 2 (in DBMeeting e' 4).
Private Const ESITO_ASSENTE As Integer = 2
' Report dei risultati (anche delle premiazioni, se Premiazioni = True).
Private Const REPORT_RISULTATI As String = "ReportRisultati"


' -----------------------------------------------------------------------------
'  PREPARAZIONE (da Form_Open delle due maschere)
' -----------------------------------------------------------------------------

' La casella "Risultati web" parte spuntata se la manifestazione prevede la
' pubblicazione online (LocalitàDati) o se ha la nuova pubblicazione (v2)
' accesa; altrimenti parte vuota. L'operatore puo' sempre cambiarla.
Public Sub PreparaBarraStampa(ByVal frm As Object)
    Dim prevista As Boolean
    On Error Resume Next
    prevista = (Nz(Forms!LocalitàDati!risultatiWeb, 0) = 1)
    If Not prevista Then prevista = PubblicazioneV2Attiva()
    frm!risultatiWeb.Enabled = True
    frm!risultatiWeb = prevista
End Sub


' -----------------------------------------------------------------------------
'  GARE INDIVIDUALI  (maschera RisultatiConRegistrazione)
' -----------------------------------------------------------------------------

' Pulsante "Stampa risultati": elabora (classifica, punti, record, web) e
' mostra l'anteprima dei risultati completi.
Public Sub AzioneStampaIndividuale(ByVal frm As Object)
    On Error GoTo errore
    DoCmd.SetWarnings False
    DoCmd.RunCommand acCmdSaveRecord
    If ElaboraGaraIndividuale(frm) Then ApriAnteprima False
uscita:
    RipristinaStampa
    Exit Sub
errore:
    GestisciErrore "modAzioniRisultati.AzioneStampaIndividuale"
    Resume uscita
End Sub

' Pulsante "Premiazioni": anteprima dei soli premiati. Se la gara non risulta
' stampata, prima la elabora (e la pubblica se richiesto) senza mostrare i
' risultati completi.
Public Sub AzionePremiazioniIndividuale(ByVal frm As Object)
    On Error GoTo errore
    DoCmd.SetWarnings False
    DoCmd.RunCommand acCmdSaveRecord
    If Not GaraStampata(frm!IdGaraLocalità) Then
        If Not ElaboraGaraIndividuale(frm) Then GoTo uscita
    End If
    ' il report legge le gare di StampaRisultati: qui puo' esserci ancora
    ' l'ultima gara stampata, anche un'altra
    ScriviGaraDaStampare frm!IdGaraLocalità
    ApriAnteprima True
uscita:
    RipristinaStampa
    Exit Sub
errore:
    GestisciErrore "modAzioniRisultati.AzionePremiazioniIndividuale"
    Resume uscita
End Sub

' Elaborazione completa di una gara individuale, SENZA anteprima: classifica e
' punti, record, pubblicazione online (se richiesta). False (con messaggio) se
' la gara non ha risultati validi.
' Stessa sequenza del menu Stampa risultati (StampaRisultati, Case 1).
Private Function ElaboraGaraIndividuale(ByVal frm As Object) As Boolean
    Dim risposta As Variant
    Dim idGL As Long
    idGL = frm!IdGaraLocalità

    Premiazioni = False
    ScriviGaraDaStampare idGL
    Call AggPuntiTabellari(1)                ' alla fine riaccende gli avvisi
    DoCmd.SetWarnings False
    EseguiQuery "cmdResetPunteggi"
    If Nz(DCount("CodiceAtleta", "QryRisultati", "IdGaraLocalità = " & idGL & " and Esitogara <> " & ESITO_ASSENTE), 0) = 0 Then
        ' gara senza risultati: online si pubblica comunque (come prima)
        If Nz(frm!risultatiWeb, False) Then Call trasferisciRisultatiWeb(CON_PASSAGGI)
        Beep
        MsgBox "Nessun Risultato valido da stampare: inserire almeno un risultato ed il relativo tempo gara"
        frm!CercaRegistrazione.SetFocus
        Exit Function
    End If

    ' primati mondiali, europei e italiani (come il menu)
    Call AggPrimatoInMeetingIscrizioni
    ' classifica e punti; segna la gara come stampata
    risposta = StampaRisultati(idGL, frm!Id)
    DoCmd.SetWarnings False
    ' coefficienti sui punti, UNA volta sola: le query moltiplicano il punteggio
    If Forms!LocalitàDati!coefficientePunti Then
        CurrentDb.Execute "delete * from Coefficienti"
        EseguiQuery "cmdAccodaCoefficienti"
        EseguiQuery "QryCalcolaPunteggioCoefficientiMaster"
        EseguiQuery "QryCalcolaPunteggioCoefficientiMasterZ"
        EseguiQuery "QryCalcolaPunteggioCoefficientiAgonisti"
    End If
    ' record della manifestazione
    If Forms!LocalitàDati!GestioneRecord Then
        EseguiQuery "cmdTempiRecordAggIdRecordInGare"
        EseguiQuery "cmdTempiRecordResetPrimatoInGare"
        EseguiQuery "cmdTempiRecordAggPrimatoInGare"
        EseguiQuery "cmdTempiRecordAggPrimatoInGareNuovi"
    End If
    ' azzera i punti oltre il limite di classifica, per gara e categoria:
    ' limite fisso oppure proporzionale agli atleti
    If Forms!LocalitàDati!LimiteGareClMSocieta <> 100 Then
        Call AzzeraPunteggiClassificaLimiteFisso
    ElseIf Forms!LocalitàDati!Percentualepunteggi <> 100 Then
        Call AzzeraPunteggiClassificaProporzionale
    End If
    If Nz(frm!risultatiWeb, False) Then Call trasferisciRisultatiWeb(CON_PASSAGGI)
    ElaboraGaraIndividuale = True
End Function


' -----------------------------------------------------------------------------
'  STAFFETTE  (maschera StaffetteRisultati)
' -----------------------------------------------------------------------------

' Pulsante "Stampa risultati": elabora e mostra l'anteprima dei risultati.
Public Sub AzioneStampaStaffetta(ByVal frm As Object)
    On Error GoTo errore
    If Not SalvaStaffettaAperta(frm) Then GoTo uscita
    If ElaboraGaraStaffetta(frm) Then ApriAnteprima False
uscita:
    RipristinaStampa
    Exit Sub
errore:
    GestisciErrore "modAzioniRisultati.AzioneStampaStaffetta"
    Resume uscita
End Sub

' Pulsante "Premiazioni" delle staffette: come per le gare individuali.
Public Sub AzionePremiazioniStaffetta(ByVal frm As Object)
    On Error GoTo errore
    If Not SalvaStaffettaAperta(frm) Then GoTo uscita
    If Not GaraStampata(frm!IdGaraLocalità) Then
        If Not ElaboraGaraStaffetta(frm) Then GoTo uscita
    End If
    ScriviGaraDaStampare frm!IdGaraLocalità
    ApriAnteprima True
uscita:
    RipristinaStampa
    Exit Sub
errore:
    GestisciErrore "modAzioniRisultati.AzionePremiazioniStaffetta"
    Resume uscita
End Sub

' Elaborazione completa di una staffetta, SENZA anteprima (vedi
' ElaboraGaraIndividuale). False (con messaggio) se non c'e' nulla da stampare.
Private Function ElaboraGaraStaffetta(ByVal frm As Object) As Boolean
    Dim risposta As Variant
    Dim idGL As Long
    idGL = frm!IdGaraLocalità

    Premiazioni = False
    ' controllo PRIMA del calcolo: staffette della gara non assenti
    If Nz(DCount("*", "Staffette", "IdGaraLocalità = " & idGL & " AND EsitoGara <> " & ESITO_ASSENTE), 0) = 0 Then
        Beep
        MsgBox "ATTENZIONE!!!" & vbCrLf & "Non è presente nessun risultato da stampare", vbExclamation + vbOKOnly, "STAMPA VUOTA"
        frm!CercaRegistrazione.SetFocus
        Exit Function
    End If
    ScriviGaraDaStampare idGL
    Call AggPuntiTabellari(1)                ' alla fine riaccende gli avvisi
    DoCmd.SetWarnings False
    ' classifica e punti della staffetta; segna la gara come stampata
    risposta = StampaRisultatiStaffetta(idGL, frm!Id)
    DoCmd.SetWarnings False
    ' riga con nomi e parziali dei frazionisti (stampa e web)
    Call AggStaffetteRigaAtleti
    ' record della manifestazione
    If Forms!LocalitàDati!GestioneRecord Then
        EseguiQuery "cmdTempiRecordAggIdRecordInStaffette"
        EseguiQuery "cmdTempiRecordResetPrimatoInStaffette"
        EseguiQuery "cmdTempiRecordAggPrimatoInStaffette"
        EseguiQuery "cmdTempiRecordAggPrimatoInStaffetteNuovi"
    End If
    ' azzera i punti oltre il limite proporzionale (come il menu)
    If Forms!LocalitàDati!PercentualepunteggiStaff <> 100 Then
        Call AzzeraPunteggiClassificaProporzionaleStaffette
    End If
    If Nz(frm!risultatiWeb, False) Then Call trasferisciRisultatiWeb(CON_PASSAGGI)
    ElaboraGaraStaffetta = True
End Function


' -----------------------------------------------------------------------------
'  BATTERIE ONLINE  (le due maschere)
' -----------------------------------------------------------------------------

' Pulsante "Batterie online": salva la riga in corso e pubblica come
' PROVVISORIE le batterie gia' disputate della gara aperta nella maschera
' (modPubblicazioneWeb.PubblicaBatterieProvvisorie). Non stampa nulla e non
' calcola classifiche: a fine gara si usa "Stampa risultati".
Public Sub AzioneBatterieOnline(ByVal frm As Object)
    Dim idGL As Long
    On Error GoTo errore

    ' salva la riga in corso, se e' stata modificata (un tempo appena scritto)
    If frm.Dirty Then DoCmd.RunCommand acCmdSaveRecord
    idGL = Nz(frm!IdGaraLocalità, 0)
    If idGL = 0 Then
        MsgBox "Scegliere prima la gara.", vbExclamation, "Batterie online"
        GoTo uscita
    End If
    Call PubblicaBatterieProvvisorie(idGL)
uscita:
    Exit Sub
errore:
    GestisciErrore "modAzioniRisultati.AzioneBatterieOnline"
    Resume uscita
End Sub


' -----------------------------------------------------------------------------
'  PARTI COMUNI
' -----------------------------------------------------------------------------

' Anteprima dei risultati (soloPremiati = False) o delle premiazioni (True).
' Le impostazioni che ReportRisultati legge all'apertura si scrivono qui, tutte
' insieme; il menu Stampa risultati le reimposta come vuole l'operatore.
' Se non c'e' nulla da mostrare si avvisa invece di aprire un report vuoto.
Private Sub ApriAnteprima(ByVal soloPremiati As Boolean)
    Dim righe As Long

    With Forms!ImpostaLocalitàMeeting
        !StampaIntestazione = False          ' stampe veloci: senza intestazione
        !SaltoPaginaSesso = False
        If soloPremiati Then !NumPremiazioni = NUMERO_PREMIATI
    End With
    flgStampaClGruppiCat = False
    StampaPassaggi = Not soloPremiati        ' premiazioni: mai i passaggi

    righe = -1                               ' se il conteggio non riesce si apre comunque il report
    On Error Resume Next
    If soloPremiati Then
        righe = Nz(DCount("*", "QryStampaPremiazioni"), 0)
    Else
        righe = Nz(DCount("IdGaraLocalità", "qryRisultatiInStampa"), 0)
    End If
    On Error GoTo 0
    If righe = 0 Then
        MsgBox "Nessun risultato da mostrare per questa gara." & vbCrLf & _
               "(Per le premiazioni servono piazzamenti validi: provare prima Stampa risultati.)", _
               vbInformation, "Stampa"
        Exit Sub
    End If
    Premiazioni = soloPremiati               ' la legge (e la azzera) Report_Open
    DoCmd.OpenReport REPORT_RISULTATI, acViewPreview
End Sub

' Alla fine di ogni azione, anche dopo un errore: avvisi e schermo riattivati e
' variabile Premiazioni azzerata (se il report non si fosse aperto, la stampa
' successiva mostrerebbe solo i premiati).
Private Sub RipristinaStampa()
    Premiazioni = False
    DoCmd.SetWarnings True
    DoCmd.Echo True
End Sub

' True se la gara risulta gia' elaborata (GareLocalità.Stampato = Si').
Private Function GaraStampata(ByVal IdGaraLocalita As Long) As Boolean
    GaraStampata = CBool(Nz(DLookup("Stampato", "GareLocalità", "IdGaraLocalità = " & IdGaraLocalita), False))
End Function

' Tabella StampaRisultati = elenco delle gare da elaborare, stampare e
' pubblicare: qui una sola, quella aperta nella maschera.
Private Sub ScriviGaraDaStampare(ByVal IdGaraLocalita As Long)
    Dim rcsSelgare As Object
    CurrentDb.Execute "Delete * From StampaRisultati"
    Set rcsSelgare = CreateObject("ADODB.Recordset")
    rcsSelgare.Open "StampaRisultati", CurrentProject.Connection, adOpenKeyset, adLockOptimistic
    rcsSelgare.AddNew
    rcsSelgare!IdGaraLocalità = IdGaraLocalita
    rcsSelgare.Update
    rcsSelgare.Close
    Set rcsSelgare = Nothing
End Sub

' Maschera staffette: salva la riga in corso. Su una riga nuova vuota non si
' puo' salvare: ci si sposta avanti e indietro per tornare sull'ultima
' staffetta. Restituisce False (con messaggio) se non c'e' una staffetta su cui
' lavorare.
Private Function SalvaStaffettaAperta(ByVal frm As Object) As Boolean
    frm!CercaRegistrazione.SetFocus
    DoCmd.SetWarnings False
    If frm.NewRecord Then
        DoCmd.Echo False
        On Error Resume Next
        DoCmd.GoToRecord , , acNext
        DoCmd.GoToRecord , , acPrevious
        On Error GoTo 0
        DoCmd.Echo True
    Else
        DoCmd.RunCommand acCmdSaveRecord
    End If
    If frm.NewRecord Or Len(Nz(frm!CercaRegistrazione, "")) = 0 Then
        MsgBox "Nessun Risultato valido da stampare"
        Exit Function
    End If
    SalvaStaffettaAperta = True
End Function
