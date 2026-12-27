Attribute VB_Name = "modTakeTime"
Option Compare Database
Option Explicit
' =============================================================================
' modTakeTime  (creato il 27/12/2026)
'
' SCOPO
'   Invia programma gare e risultati al servizio Take Time (app di
'   consultazione dei risultati di nuoto) durante la manifestazione.
'   Specifiche: "Timing API integration guide (v3)", due soli indirizzi:
'     POST        /insert/competition     manifestazione + programma
'     POST/DELETE /insert/event_results   risultati di una gara
'
' MODULO COMUNE: file identico in DBMaster e DBMeeting. Le poche differenze
' dipendono da NOME_APPLICATIVO (modCostantiApplicativo / modDBMCostanti).
'
' COME LAVORA
'   Non c'e' una coda di messaggi: per ogni gara si confronta cio' che c'e'
'   nel database con cio' che e' stato inviato l'ultima volta (file locali) e
'   si manda solo la differenza. Quindi:
'   - se manca internet non si perde nulla: al primo invio riuscito parte
'     anche tutto l'arretrato;
'   - un tempo corretto si rimanda (il servizio sostituisce il precedente);
'   - un risultato tolto (squalifica, assenza, atleta sbagliato) viene
'     CANCELLATO dal servizio, che non accetta "SQ" al posto del tempo.
'   Legge soltanto: nel backend non scrive niente.
'
' UNA GARA DEL SERVIZIO ("event") corrisponde a:
'   - una riga di GareLocalità;
'   - in DBMaster le gare individuali miste (Z) diventano due, F e M, come
'     nell'indice online; in DBMeeting restano una sola gara "X";
'   - per le staffette, una per ogni categoria: il servizio ammette una sola
'     staffetta per societa' in ogni gara, e nei master la stessa societa' ne
'     ha spesso una per fascia d'eta'.
'   Piu' giorni = piu' manifestazioni con lo stesso nome e data diversa.
'
' ORARIO DELLA GARA
'   Fa parte dell'identita' della gara nel servizio: se cambiasse a meta'
'   manifestazione nascerebbe una gara doppia. Percio' al primo invio viene
'   CONGELATO in scambio.ini. Si prende dalla previsione tempi (PTSequenza); se
'   manca: inizio del turno + 1 minuto per ogni numero di gara.
'   Due gare con stesso turno, stile, sesso e orario (es. le categorie di una
'   staffetta) si distinguono aggiungendo 1 secondo.
'
' NON SI INVIANO: gare Giovanissimi, australiane, risultati con esito diverso
'   da "Valida", tempi a zero, atleti senza anno di nascita o senza sesso.
'   Ogni esclusione va nel registro (cartella Log).
'
' FILE LOCALI  AppoggioFile\taketime\<comitato>_<IdLocalità>\
'   scambio.ini   interruttore, nome inviato, orari congelati, stato delle gare
'   G....txt      ultimo invio riuscito di ogni gara
'
' CHIAVE DEL SERVIZIO (finestra Immediata, una volta sola per programma)
'   ImpostaCredenzialiFtp "TAKETIME"
'     Server   = https://api.take-time.it
'     Utente   = api            (non usato, ma la maschera lo richiede)
'     Password = la chiave ricevuta dallo sviluppatore (viene salvata cifrata)
'     Cartella = /
'
' QUALI MANIFESTAZIONI (scelta di Fabio, 27/12/2026)
'   Solo FIN: agonisti (DBMeeting) e master (DBMaster). In UISP l'invio non si
'   accende. Invia solo la postazione che gestisce i risultati: orari congelati
'   e ultimo invio sono file di quel PC, con due PC nascerebbero gare doppie.
'   Finche' non si accende (TakeTimeAttivaDisattiva) non parte nulla.
'
' FUNZIONI DA MENU (Azione  =NomeFunzione())
'   TakeTimeAttivaDisattiva   accende/spegne l'invio per la manifestazione aperta
'   TakeTimeReinviaTutto      emergenza: rimanda tutto, anche se invariato
'   TakeTimeProvaCollegamento controlla indirizzo e chiave, senza scrivere niente
' FUNZIONI CHIAMATE DAL PROGRAMMA (nessuna voce di menu: partono da sole)
'   TakeTimeInviaProgramma    invia (o aggiorna) il programma gare
'   TakeTimeSincronizza       invia le novita' di una gara o di tutte
'   TakeTimeInviaGareStampate invia le gare appena stampate e le chiude
'
' AGGANCI NEL PROGRAMMA (tutti con "If TakeTimeAttivo()")
'   Nuoto.CreaIndiceGare          -> TakeTimeInviaProgramma True
'   Nuoto.trasferisciRisultatiWeb -> TakeTimeInviaGareStampate
'   modPubblicazioneWeb.PubblicaBatterieProvvisorie -> TakeTimeSincronizza
'     (pulsante "Batterie online" e voce di menu di tutte le gare in corso)
'
' ERRORI: un problema di Take Time non ferma mai la gara. Tutto va nel
' registro; a video solo il PRIMO errore della sessione (o sempre, per le
' funzioni lanciate da menu).
' =============================================================================

' Profilo di ConfigFtp che contiene indirizzo e chiave.
Private Const TT_PROFILO As String = "TAKETIME"
' REGOLABILE: tipo inviato per le gare a serie (Livello "D"), che per il
' servizio non esistono: BATTERIE oppure FINALI.
Private Const TT_TIPO_SERIE As String = "BATTERIE"
' REGOLABILE: categoria delle gare individuali di DBMaster.
Private Const TT_CATEGORIA_MASTER As String = "Master"
' Tempi massimi di attesa in millisecondi: indirizzo, collegamento, invio, risposta.
Private Const TT_ATTESA_DNS As Long = 4000
Private Const TT_ATTESA_COLLEGAMENTO As Long = 4000
Private Const TT_ATTESA_INVIO As Long = 10000
Private Const TT_ATTESA_RISPOSTA As Long = 20000
' Dopo un errore di rete gli invii automatici si sospendono per questi secondi,
' per non far aspettare chi stampa. Le funzioni da menu provano sempre.
Private Const TT_PAUSA_RETE As Long = 60
' Limiti del servizio: 1000 risultati e 512 KB per richiesta (qui piu' prudenti).
Private Const TT_MAX_RISULTATI As Long = 500
Private Const TT_MAX_CARATTERI As Long = 400000
' EsitoGara "Valida" (uguale nei due programmi).
Private Const TT_ESITO_VALIDO As Integer = 1
Private Const TT_dbOpenSnapshot As Long = 4

' Esiti interni di un invio.
Private Const TT_OK As Integer = 0
Private Const TT_ERR_RETE As Integer = 1       ' riprovare piu' tardi
Private Const TT_ERR_CHIAVE As Integer = 2     ' chiave mancante o rifiutata
Private Const TT_ERR_DATI As Integer = 3       ' richiesta rifiutata dal servizio

Private mErroreGiaSegnalato As Boolean
Private mUltimoErroreRete As Date
Private mAvvisi As Collection                  ' esclusioni dell'invio in corso

#If VBA7 Then
    Private Declare PtrSafe Function IniLeggiTT Lib "kernel32" Alias "GetPrivateProfileStringA" ( _
        ByVal lpAppName As String, ByVal lpKeyName As String, ByVal lpDefault As String, _
        ByVal lpReturnedString As String, ByVal nSize As Long, ByVal lpFileName As String) As Long
    Private Declare PtrSafe Function IniScriviTT Lib "kernel32" Alias "WritePrivateProfileStringA" ( _
        ByVal lpAppName As String, ByVal lpKeyName As String, ByVal lpString As String, _
        ByVal lpFileName As String) As Long
#Else
    Private Declare Function IniLeggiTT Lib "kernel32" Alias "GetPrivateProfileStringA" ( _
        ByVal lpAppName As String, ByVal lpKeyName As String, ByVal lpDefault As String, _
        ByVal lpReturnedString As String, ByVal nSize As Long, ByVal lpFileName As String) As Long
    Private Declare Function IniScriviTT Lib "kernel32" Alias "WritePrivateProfileStringA" ( _
        ByVal lpAppName As String, ByVal lpKeyName As String, ByVal lpString As String, _
        ByVal lpFileName As String) As Long
#End If


' =============================================================================
'  INTERRUTTORE
' =============================================================================

' True se l'invio e' acceso per la manifestazione aperta. Controlla anche la
' data del primo turno: se il backend e' stato sostituito e lo stesso
' IdLocalità indica ora un'altra manifestazione, l'invio risulta spento.
Public Function TakeTimeAttivo() As Boolean
    On Error GoTo Fine
    If IdLocalitaAperta() = 0 Then Exit Function
    If LeggiIni("Manifestazione", "Attiva") <> "1" Then Exit Function
    TakeTimeAttivo = (LeggiIni("Manifestazione", "PrimoGiorno") = PrimoGiorno())
Fine:
End Function

' Funzione da menu: accende o spegne l'invio per la manifestazione aperta.
Public Function TakeTimeAttivaDisattiva()
    Dim Nome As String, Luogo As String
    On Error GoTo errore

    ' solo gare FIN: per inviare anche la UISP basta togliere questo controllo
    If UCase$(Nz(Forms("inizio").Controls("Comitato").Value, "")) = "UISP" Then
        MsgBox "L'invio a Take Time e' previsto solo per le gare FIN.", vbInformation, "Take Time"
        Exit Function
    End If
    If IdLocalitaAperta() = 0 Then
        MsgBox "Aprire prima la manifestazione.", vbExclamation, "Take Time"
        Exit Function
    End If
    If TakeTimeAttivo() Then
        If MsgBox("L'invio a Take Time e' ACCESO per questa manifestazione:" & vbCrLf & _
                  LeggiIni("Manifestazione", "Nome") & " (" & LeggiIni("Manifestazione", "Luogo") & ")" & vbCrLf & vbCrLf & _
                  "Vuoi spegnerlo? I risultati gia' inviati restano nell'app.", _
                  vbQuestion + vbYesNo + vbDefaultButton2, "Take Time") = vbYes Then
            ScriviIni "Manifestazione", "Attiva", "0"
        End If
        Exit Function
    End If

    If Len(PrimoGiorno()) = 0 Then
        MsgBox "La manifestazione non ha turni con la data: completare prima i turni.", vbExclamation, "Take Time"
        Exit Function
    End If
    ' dati rimasti di un'altra manifestazione con lo stesso numero: si mettono da parte
    If Len(LeggiIni("Manifestazione", "PrimoGiorno")) > 0 And LeggiIni("Manifestazione", "PrimoGiorno") <> PrimoGiorno() Then
        If MsgBox("Per questo numero di manifestazione ci sono gia' dati di invio con un'altra data (" & _
                  LeggiIni("Manifestazione", "PrimoGiorno") & ")." & vbCrLf & vbCrLf & _
                  "Li metto da parte e ricomincio da zero?", vbQuestion + vbYesNo, "Take Time") <> vbYes Then Exit Function
        ArchiviaCartella
    End If

    Nome = LeggiIni("Manifestazione", "Nome")
    Luogo = LeggiIni("Manifestazione", "Luogo")
    If Len(Nome) = 0 Then
        Nome = InputBox("Nome della manifestazione nell'app." & vbCrLf & vbCrLf & _
                        "Attenzione: dopo il primo invio non si puo' piu' cambiare.", "Take Time", PrimaRiga(DatoLocalita("Descrizione")))
        If Len(PulisciNome(Nome)) = 0 Then Exit Function
        Luogo = InputBox("Citta' della manifestazione nell'app (es. Livorno):", "Take Time", DatoLocalita("Località"))
        If Len(PulisciNome(Luogo)) = 0 Then Exit Function
    End If
    If Not TakeTimeAccendi(Nome, Luogo) Then Exit Function
    If MsgBox("Invio a Take Time acceso." & vbCrLf & vbCrLf & "Mando adesso il programma gare?" & vbCrLf & _
              "(meglio dopo aver calcolato la previsione tempi: gli orari inviati non cambiano piu')", _
              vbQuestion + vbYesNo, "Take Time") = vbYes Then TakeTimeInviaProgramma
    Exit Function
errore:
    Segnala "TakeTimeAttivaDisattiva", Err.Description, True
End Function

' Accende l'invio con nome e luogo indicati (nessuna domanda).
Public Function TakeTimeAccendi(ByVal Nome As String, ByVal Luogo As String) As Boolean
    If IdLocalitaAperta() = 0 Or Len(PrimoGiorno()) = 0 Then Exit Function
    CreaCartellaTT CartellaTT()
    ScriviIni "Manifestazione", "Nome", PulisciNome(Nome)
    ScriviIni "Manifestazione", "Luogo", PulisciNome(Luogo)
    ScriviIni "Manifestazione", "PrimoGiorno", PrimoGiorno()
    ScriviIni "Manifestazione", "Attiva", "1"
    mErroreGiaSegnalato = False
    TakeTimeAccendi = True
End Function


' =============================================================================
'  FUNZIONI DI INVIO
' =============================================================================

' Invia tutto il programma gare (all'accensione, o da CreaIndiceGare con silenzioso).
Public Function TakeTimeInviaProgramma(Optional ByVal silenzioso As Boolean = False) As Boolean
    Dim Gare As Collection, ev As Variant, esito As Integer, motivo As String
    On Error GoTo errore
    If Not Pronto(silenzioso) Then Exit Function
    Set mAvvisi = New Collection
    Set Gare = LeggiGare()
    If Gare.Count = 0 Then
        Segnala "TakeTimeInviaProgramma", "Nessuna gara da inviare.", Not silenzioso
        Exit Function
    End If
    For Each ev In Gare
        ev("stato") = StatoGara(ev, 0)
    Next ev
    DoCmd.Hourglass True
    esito = InviaProgramma(Gare, motivo)
    DoCmd.Hourglass False
    ScriviAvvisi
    If esito <> TT_OK Then
        Segnala "TakeTimeInviaProgramma", motivo, Not silenzioso
        Exit Function
    End If
    RegistraEvento "modTakeTime.TakeTimeInviaProgramma", "Programma inviato: " & Gare.Count & " gare"
    TakeTimeInviaProgramma = True
    If Not silenzioso Then MsgBox "Programma inviato: " & Gare.Count & " gare." & TestoAvvisi(), vbInformation, "Take Time"
    Exit Function
errore:
    motivo = Err.Description
    DoCmd.Hourglass False
    Segnala "TakeTimeInviaProgramma", motivo, Not silenzioso
End Function

' Invia cio' che e' cambiato in tutte le gare, o in una sola (batterie online).
Public Function TakeTimeSincronizza(Optional ByVal soloIdGaraLocalita As Long = 0, _
                                    Optional ByVal silenzioso As Boolean = False) As Boolean
    Dim filtro As Object
    If soloIdGaraLocalita <> 0 Then
        Set filtro = CreateObject("Scripting.Dictionary")
        filtro(CStr(soloIdGaraLocalita)) = True
    End If
    TakeTimeSincronizza = Sincronizza(filtro, False, silenzioso)
End Function

' Chiamata da Nuoto.trasferisciRisultatiWeb: le gare appena stampate (tabella
' StampaRisultati) passano a FINISHED e si inviano i loro risultati.
Public Sub TakeTimeInviaGareStampate()
    Dim rs As Object, filtro As Object
    On Error GoTo errore
    Set filtro = CreateObject("Scripting.Dictionary")
    Set rs = CurrentDb.OpenRecordset("SELECT [IdGaraLocalità] AS IdG FROM StampaRisultati", TT_dbOpenSnapshot)
    Do Until rs.EOF
        filtro(CStr(rs!idG)) = True
        rs.MoveNext
    Loop
    rs.Close
    If filtro.Count > 0 Then Sincronizza filtro, True, True
    Exit Sub
errore:
    Segnala "TakeTimeInviaGareStampate", Err.Description
End Sub

' Rimanda tutti i risultati anche se risultano gia' inviati (da menu). I file
' dell'ultimo invio restano, cosi' i risultati tolti vengono comunque cancellati.
Public Function TakeTimeReinviaTutto() As Boolean
    TakeTimeReinviaTutto = Sincronizza(Nothing, False, False, True)
End Function

' Controlla indirizzo e chiave: chiede di cancellare un risultato da una
' manifestazione che non esiste. La risposta 404 vuol dire che la chiave e'
' stata accettata; il servizio non modifica nulla.
Public Function TakeTimeProvaCollegamento(Optional ByVal silenzioso As Boolean = False) As Boolean
    Dim Corpo As String, risposta As String, Codice As Long, testo As String
    On Error GoTo errore
    Corpo = "{""name"":""PROVA COLLEGAMENTO"",""location"":""NESSUNA"",""date"":""1900-01-01""," & _
            """session_name"":""PROVA"",""race_time"":""1900-01-01T00:00:00+01:00"",""style"":""50 Stile Libero""," & _
            """gender"":""M"",""results"":[{""athlete_name"":""PROVA PROVA"",""athlete_year"":1900,""team_name"":""PROVA""}]}"
    Codice = ChiamaServizio("DELETE", "/insert/event_results", Corpo, risposta)
    Select Case Codice
        Case 404, 200: testo = "Collegamento riuscito: indirizzo e chiave sono corretti.": TakeTimeProvaCollegamento = True
        Case Else: testo = "Collegamento NON riuscito. " & descrizioneErrore(Codice, risposta)
    End Select
    RegistraEvento "modTakeTime.TakeTimeProvaCollegamento", testo
    If Not silenzioso Then MsgBox testo, IIf(TakeTimeProvaCollegamento, vbInformation, vbExclamation), "Take Time"
    Exit Function
errore:
    Segnala "TakeTimeProvaCollegamento", Err.Description, Not silenzioso
End Function

' Cuore dello scambio. filtro = gare da controllare (Nothing = tutte).
' ufficiali = True se le gare del filtro sono state appena stampate.
Private Function Sincronizza(ByVal filtro As Object, ByVal ufficiali As Boolean, ByVal silenzioso As Boolean, _
                             Optional ByVal forza As Boolean = False) As Boolean
    Dim Gare As Collection, daAggiornare As New Collection
    Dim ev As Variant, esito As Integer, motivo As String, Dettaglio As String
    Dim inviate As Long, rifiutate As Long, cambiata As Boolean, scelta As Boolean
    On Error GoTo errore

    If Not Pronto(silenzioso) Then Exit Function
    If silenzioso And ReteInPausa() Then
        ' rete appena caduta: la gara resta in arretrato e parte al prossimo invio
        SegnaStampate filtro, ufficiali
        ScriviIni "Manifestazione", "Arretrati", "1"
        Exit Function
    End If
    SegnaStampate filtro, ufficiali
    ' con dell'arretrato si controllano tutte le gare, non solo quelle richieste
    If LeggiIni("Manifestazione", "Arretrati") = "1" Then Set filtro = Nothing

    Set mAvvisi = New Collection
    DoCmd.Hourglass True
    Set Gare = LeggiGare()

    ' 1. programma: gare nuove, con identita' cambiata o con un nuovo stato
    For Each ev In Gare
        scelta = (filtro Is Nothing)
        If Not scelta Then scelta = filtro.Exists(CStr(ev("idGL")))
        ev("scelta") = scelta
        If scelta Then
            Set ev("risultati") = LeggiRisultati(ev)
            ev("stato") = StatoGara(ev, ev("risultati").Count)
            If LeggiIni(ev("chiave"), "Stato") <> ev("stato") Or LeggiIni(ev("chiave"), "Identita") <> ev("identita") Then daAggiornare.Add ev
        End If
    Next ev
    If daAggiornare.Count > 0 Then
        esito = InviaProgramma(daAggiornare, motivo)
        If esito <> TT_OK Then GoTo interrotto
    End If

    ' 2. risultati
    For Each ev In Gare
        If ev("scelta") Then
            esito = SincronizzaGara(ev, forza, cambiata, motivo)
            Select Case esito
                Case TT_OK
                    If cambiata Then inviate = inviate + 1
                Case TT_ERR_DATI
                    ' problema di questa sola gara: si continua con le altre
                    rifiutate = rifiutate + 1
                    Dettaglio = Dettaglio & vbCrLf & "- " & DescrizioneGara(ev) & ": " & motivo
                    RegistraEvento "modTakeTime.Sincronizza", DescrizioneGara(ev) & ": " & motivo
                Case Else
                    GoTo interrotto
            End Select
        End If
    Next ev

    ' 3. gare sparite dal database (es. staffetta passata a un'altra categoria)
    esito = TogliGareSparite(Gare, filtro, inviate, motivo)
    If esito <> TT_OK Then GoTo interrotto

    If filtro Is Nothing Then ScriviIni "Manifestazione", "Arretrati", IIf(rifiutate > 0, "1", "0")
    If rifiutate > 0 Then ScriviIni "Manifestazione", "Arretrati", "1"
    DoCmd.Hourglass False
    ScriviAvvisi
    If inviate > 0 Then RegistraEvento "modTakeTime.Sincronizza", "Gare aggiornate: " & inviate
    Sincronizza = (rifiutate = 0)
    If rifiutate > 0 Then
        Segnala "Sincronizza", "Il servizio ha rifiutato " & rifiutate & " gare:" & Dettaglio, Not silenzioso
    ElseIf Not silenzioso Then
        MsgBox IIf(inviate = 0, "Nessuna novita' da inviare: l'app e' gia' aggiornata.", "Gare aggiornate nell'app: " & inviate & ".") & _
               TestoAvvisi(), vbInformation, "Take Time"
    End If
    Exit Function

interrotto:
    DoCmd.Hourglass False
    ScriviAvvisi
    ScriviIni "Manifestazione", "Arretrati", "1"
    If esito = TT_ERR_RETE Then mUltimoErroreRete = Now
    Segnala "Sincronizza", motivo & vbCrLf & "I risultati non inviati partiranno da soli al prossimo invio.", Not silenzioso
    Exit Function
errore:
    motivo = Err.Description
    DoCmd.Hourglass False
    On Error Resume Next
    ScriviIni "Manifestazione", "Arretrati", "1"
    Segnala "Sincronizza", motivo, Not silenzioso
End Function

' Cancella dal servizio i risultati delle gare gia' inviate che nel database
' non esistono piu' (file G....txt senza la gara corrispondente).
Private Function TogliGareSparite(ByVal Gare As Collection, ByVal filtro As Object, ByRef inviate As Long, ByRef motivo As String) As Integer
    Dim presenti As Object, ev As Variant, NomeFile As String, file As New Collection, voce As Variant
    Dim chiave As String, idG As String, Intestazione As String, impronta As String, vecchi As Object
    Set presenti = CreateObject("Scripting.Dictionary")
    For Each ev In Gare
        presenti(ev("chiave")) = True
    Next ev
    NomeFile = Dir(CartellaTT() & "G*.txt")
    Do While Len(NomeFile) > 0
        file.Add NomeFile
        NomeFile = Dir()
    Loop
    For Each voce In file
        chiave = Left$(voce, Len(voce) - 4)
        idG = mID$(Split(chiave, "_")(0), 2)
        If Not presenti.Exists(chiave) Then
            If filtro Is Nothing Then
                LeggiUltimoInvio chiave, Intestazione, impronta, vecchi
            ElseIf filtro.Exists(idG) Then
                LeggiUltimoInvio chiave, Intestazione, impronta, vecchi
            Else
                Set vecchi = CreateObject("Scripting.Dictionary")
            End If
            If vecchi.Count > 0 Then
                TogliGareSparite = InviaRisultati("DELETE", Nothing, Intestazione, "[" & Join(vecchi.Keys, ",") & "]", motivo)
                If TogliGareSparite <> TT_OK Then Exit Function
                inviate = inviate + 1
                vecchi.RemoveAll
                ScriviUltimoInvio chiave, Intestazione, "", vecchi
            End If
        End If
    Next voce
End Function
' Ricorda che le gare sono state stampate (vale anche se poi la rete manca).
Private Sub SegnaStampate(ByVal filtro As Object, ByVal ufficiali As Boolean)
    Dim voce As Variant
    If Not ufficiali Or filtro Is Nothing Then Exit Sub
    For Each voce In filtro.Keys
        ScriviIni "Stampate", CStr(voce), "1"
    Next voce
End Sub

' Allinea i risultati di una gara: prima toglie quelli che non ci sono piu',
' poi invia quelli attuali. "cambiata" = True se ha mandato qualcosa.
Private Function SincronizzaGara(ByVal ev As Object, ByVal forza As Boolean, ByRef cambiata As Boolean, ByRef motivo As String) As Integer
    Dim vecchi As Object, attuali As Object, lotto As Collection
    Dim ris As Variant, voce As Variant, togliere As String
    Dim intestazioneVecchia As String, impronta As String, improntaVecchia As String
    Dim lunghezza As Long, esito As Integer, spostata As Boolean

    cambiata = False
    LeggiUltimoInvio ev("chiave"), intestazioneVecchia, improntaVecchia, vecchi
    Set attuali = CreateObject("Scripting.Dictionary")
    For Each ris In ev("risultati")
        attuali(ris("canc")) = True
        impronta = impronta & ris("json")
    Next ris
    spostata = (Len(intestazioneVecchia) > 0 And intestazioneVecchia <> ev("intestazione"))
    If Not forza And Not spostata And impronta = improntaVecchia Then Exit Function      ' niente di nuovo

    ' risultati tolti (o tutti, se la gara ha cambiato identita')
    For Each voce In vecchi.Keys
        If spostata Or Not attuali.Exists(voce) Then togliere = togliere & IIf(Len(togliere) > 0, ",", "") & voce
    Next voce
    If Len(togliere) > 0 Then
        esito = InviaRisultati("DELETE", ev, intestazioneVecchia, "[" & togliere & "]", motivo)
        If esito <> TT_OK Then SincronizzaGara = esito: Exit Function
        cambiata = True
    End If

    ' risultati attuali, a lotti
    Set lotto = New Collection
    For Each ris In ev("risultati")
        If lotto.Count >= TT_MAX_RISULTATI Or lunghezza + Len(ris("json")) > TT_MAX_CARATTERI Then
            esito = InviaLotto(ev, lotto, motivo)
            If esito <> TT_OK Then SincronizzaGara = esito: Exit Function
            Set lotto = New Collection
            lunghezza = 0
        End If
        lotto.Add ris
        lunghezza = lunghezza + Len(ris("json"))
    Next ris
    If lotto.Count > 0 Then
        esito = InviaLotto(ev, lotto, motivo)
        If esito <> TT_OK Then SincronizzaGara = esito: Exit Function
        cambiata = True
    End If
    ScriviUltimoInvio ev("chiave"), ev("intestazione"), impronta, attuali
End Function

' Invia un lotto. Il servizio rifiuta tutto il lotto se un solo risultato non
' va bene, indicandone la posizione: quello si toglie (con avviso) e si riprova,
' cosi' un atleta sbagliato non blocca la gara intera.
Private Function InviaLotto(ByVal ev As Object, ByVal lotto As Collection, ByRef motivo As String) As Integer
    Dim testo As String, ris As Variant, esito As Integer, Posizione As Long
    Do
        testo = ""
        For Each ris In lotto
            testo = testo & IIf(Len(testo) > 0, ",", "") & ris("json")
        Next ris
        esito = InviaRisultati("POST", ev, ev("intestazione"), "[" & testo & "]", motivo, Posizione)
        If esito <> TT_ERR_DATI Or Posizione < 0 Or Posizione >= lotto.Count Then Exit Do
        avviso DescrizioneGara(ev) & ", " & lotto(Posizione + 1)("nome") & ": risultato rifiutato dal servizio (" & motivo & ")"
        lotto.Remove Posizione + 1
        If lotto.Count = 0 Then esito = TT_OK: Exit Do
    Loop
    InviaLotto = esito
End Function

' Una richiesta a /insert/event_results. "posizione" = risultato rifiutato (-1
' se il servizio non lo indica). Se la gara non c'e' ancora sul servizio (404)
' la crea e riprova una volta.
Private Function InviaRisultati(ByVal metodo As String, ByVal ev As Object, ByVal Intestazione As String, ByVal elenco As String, _
                                ByRef motivo As String, Optional ByRef Posizione As Long = -1) As Integer
    Dim risposta As String, Codice As Long, Corpo As String, unaGara As New Collection
    Posizione = -1
    Corpo = "{" & Intestazione & ",""results"":" & elenco & "}"
    Codice = ChiamaServizio(metodo, "/insert/event_results", Corpo, risposta)
    If Codice = 404 Then
        If metodo = "DELETE" Then Exit Function          ' gara inesistente: niente da togliere
        unaGara.Add ev
        InviaRisultati = InviaProgramma(unaGara, motivo)
        If InviaRisultati <> TT_OK Then Exit Function
        Codice = ChiamaServizio(metodo, "/insert/event_results", Corpo, risposta)
    End If
    InviaRisultati = TipoErrore(Codice)
    If InviaRisultati <> TT_OK Then
        motivo = descrizioneErrore(Codice, risposta)
        If InviaRisultati = TT_ERR_DATI Then Posizione = PosizioneRifiutata(risposta)
    End If
End Function

' POST /insert/competition: una richiesta per ogni giorno di gara. Se riesce
' ricorda identita', orario e stato delle gare inviate.
Private Function InviaProgramma(ByVal Gare As Collection, ByRef motivo As String) As Integer
    Dim giorni As Object, giorno As Variant, ev As Variant, voci As String, Vasca As String
    Dim risposta As String, Codice As Long
    Set giorni = CreateObject("Scripting.Dictionary")
    For Each ev In Gare
        giorni(ev("data")) = True
    Next ev
    For Each giorno In giorni.Keys
        voci = "": Vasca = ""
        For Each ev In Gare
            If ev("data") = giorno Then
                If Len(Vasca) = 0 Then Vasca = ev("vasca")
                voci = voci & IIf(Len(voci) > 0, ",", "") & "{" & Coppia("session_name", ev("sessione")) & "," & _
                       Coppia("race_time", ev("orario")) & "," & Coppia("style", ev("stile")) & "," & _
                       Coppia("gender", ev("genere")) & "," & Coppia("category", ev("categoria")) & "," & _
                       Coppia("status", ev("stato")) & "," & Coppia("type", ev("tipo")) & "}"
            End If
        Next ev
        Codice = ChiamaServizio("POST", "/insert/competition", "{" & IntestazioneGiorno(CStr(giorno)) & "," & _
                 Coppia("pool", Vasca) & ",""is_master"":" & IIf(ProgrammaMaster(), "true", "false") & _
                 ",""program"":[" & voci & "]}", risposta)
        InviaProgramma = TipoErrore(Codice)
        If InviaProgramma <> TT_OK Then
            motivo = "Programma del " & giorno & " non inviato. " & descrizioneErrore(Codice, risposta)
            Exit Function
        End If
        For Each ev In Gare
            If ev("data") = giorno Then
                ScriviIni ev("chiave"), "Identita", ev("identita")
                ScriviIni ev("chiave"), "Orario", ev("orario")
                ScriviIni ev("chiave"), "Stato", ev("stato")
            End If
        Next ev
    Next giorno
End Function


' =============================================================================
'  LETTURA DELLE GARE
' =============================================================================

' Gare da inviare, ognuna un dizionario con i dati nel formato del servizio.
Private Function LeggiGare() As Collection
    Dim rs As Object, elenco As New Collection, previsti As Object
    Dim Staffetta As Boolean, Sesso As String, voce As Variant, varianti As Collection
    Dim ev As Object, Base As Date, sql As String, Stile As String

    Set LeggiGare = elenco
    Set previsti = OrariPrevisti()
    sql = "SELECT G.[IdGaraLocalità] AS IdG, G.Turno, G.GaraNum, G.IdGara, G.Sesso, G.Livello, G.IdVasca, G.Stampato, " & _
          "D.Descrizione, D.Staffetta, T.DataI, T.Periodo, T.InizioGare " & _
          "FROM ([GareLocalità] AS G INNER JOIN Distanze AS D ON G.IdGara = D.IdGara) " & _
          "INNER JOIN [LocalitàTurni] AS T ON (G.[IdLocalità] = T.[IdLocalità]) AND (G.Turno = T.Turno) " & _
          "WHERE G.[IdLocalità] = " & IdLocalitaAperta() & _
          " AND (G.Giovanissimi = False OR G.Giovanissimi Is Null) AND Left(G.IdGara, 3) <> 'Aus' " & _
          "ORDER BY T.DataI, G.Turno, G.GaraNum, G.[IdGaraLocalità]"
    Set rs = CurrentDb.OpenRecordset(sql, TT_dbOpenSnapshot)
    Do Until rs.EOF
        Staffetta = (Nz(rs!Staffetta, 0) <> 0)
        Sesso = UCase$(Nz(rs!Sesso, ""))
        Stile = StileServizio(Nz(rs!IdGara, ""), Nz(rs!Descrizione, ""))
        Set varianti = New Collection
        If Not IsDate(rs!DataI) Then
            avviso "Turno " & rs!Turno & " senza data: gare non inviate."
        ElseIf Staffetta And Not (LCase$(Stile) Like "#x#*") Then
            avviso "Staffetta " & rs!IdGara & ": formato non previsto dal servizio, non inviata."
        ElseIf Staffetta Then
            Set varianti = CategorieStaffetta(rs!idG)
        ElseIf Sesso = "F" Or Sesso = "M" Then
            varianti.Add Array(Sesso, "", "")
        ElseIf ProgrammaMaster() Then
            varianti.Add Array("F", "F", "")
            varianti.Add Array("M", "M", "")
        Else
            varianti.Add Array("X", "", "")
        End If

        ' voce = Array(genere per il servizio, filtro sul sesso nel database, categoria staffetta)
        For Each voce In varianti
            Set ev = CreateObject("Scripting.Dictionary")
            ev("idGL") = CLng(rs!idG)
            ev("staffetta") = Staffetta
            ev("genere") = voce(0)
            ev("sessoDb") = voce(1)
            ev("catStaffetta") = voce(2)
            ev("chiave") = "G" & rs!idG & "_" & voce(0) & IIf(Len(voce(2)) > 0, "_" & SoloAlfanumerici(CStr(voce(2))), "")
            ev("data") = Format$(rs!DataI, "yyyy\-mm\-dd")
            ev("sessione") = "Turno " & rs!Turno & NomePeriodo(Nz(rs!Periodo, ""))
            ev("stile") = Stile
            ev("tipo") = TipoServizio(Nz(rs!Livello, ""))
            ev("vasca") = Nz(rs!IdVasca, 25) & "m"
            ev("gara") = Nz(rs!GaraNum, 0)
            ev("stampato") = (Nz(rs!Stampato, 0) <> 0)
            If Staffetta Then
                ev("categoria") = DescrizioneCategoria(CStr(voce(2)))
            Else
                ev("categoria") = CategoriaGara(rs!idG)
            End If
            If previsti.Exists(CStr(rs!idG)) Then
                Base = DateValue(rs!DataI) + TimeValue(previsti(CStr(rs!idG)))
            Else
                Base = DateValue(rs!DataI) + DateAdd("n", Nz(rs!GaraNum, 1) - 1, TimeValue(Nz(rs!InizioGare, #9:00:00 AM#)))
            End If
            ev("base") = Base
            ' identita' senza l'orario: se resta uguale vale l'orario congelato
            ev("identita") = ev("data") & "|" & ev("sessione") & "|" & ev("stile") & "|" & ev("genere")
            elenco.Add ev
        Next voce
        rs.MoveNext
    Loop
    rs.Close
    AssegnaOrari elenco
End Function

' Orario definitivo di ogni gara: quello congelato se la gara e' gia' stata
' inviata, altrimenti quello previsto. Aggiunge 1 secondo finche' la gara non e'
' distinguibile dalle altre con stesso turno, stile e sesso.
Private Sub AssegnaOrari(ByVal Gare As Collection)
    Dim usati As Object, ev As Variant, ora As Date, orario As String
    Set usati = CreateObject("Scripting.Dictionary")
    For Each ev In Gare
        ev("orario") = ""
        If LeggiIni(ev("chiave"), "Identita") = ev("identita") Then
            ev("orario") = LeggiIni(ev("chiave"), "Orario")
            If Len(ev("orario")) > 0 Then usati(ev("identita") & "|" & ev("orario")) = True
        End If
    Next ev
    For Each ev In Gare
        If Len(ev("orario")) = 0 Then
            ora = ev("base")
            orario = OrarioIso(ora)
            Do While usati.Exists(ev("identita") & "|" & orario)
                ora = DateAdd("s", 1, ora)
                orario = OrarioIso(ora)
            Loop
            ev("orario") = orario
            usati(ev("identita") & "|" & orario) = True
        End If
        ev("intestazione") = IntestazioneGiorno(ev("data")) & "," & Coppia("session_name", ev("sessione")) & "," & _
                             Coppia("race_time", ev("orario")) & "," & Coppia("style", ev("stile")) & "," & Coppia("gender", ev("genere"))
    Next ev
End Sub

' Sesso e categorie delle staffette iscritte. Senza squadre la gara non si
' invia ancora: si aggiunge da sola appena ce ne sono.
Private Function CategorieStaffetta(ByVal idGL As Long) As Collection
    Dim rs As Object, elenco As New Collection, Sesso As String
    Set rs = CurrentDb.OpenRecordset("SELECT DISTINCT Sesso, CategoriaStaffetta FROM Staffette WHERE [IdGaraLocalità] = " & idGL & _
                                     " ORDER BY Sesso, CategoriaStaffetta", TT_dbOpenSnapshot)
    Do Until rs.EOF
        Sesso = UCase$(Nz(rs!Sesso, ""))
        elenco.Add Array(IIf(Sesso = "F" Or Sesso = "M", Sesso, "X"), Sesso, Nz(rs!CategoriaStaffetta, ""))
        rs.MoveNext
    Loop
    rs.Close
    Set CategorieStaffetta = elenco
End Function

' SCHEDULED senza risultati, IN_PROGRESS con almeno un tempo, FINISHED dopo la
' stampa dei risultati. Da FINISHED non si torna indietro.
Private Function StatoGara(ByVal ev As Object, ByVal numRisultati As Long) As String
    Dim precedente As String
    precedente = LeggiIni(ev("chiave"), "Stato")
    If precedente = "FINISHED" Or ev("stampato") Or LeggiIni("Stampate", CStr(ev("idGL"))) = "1" Then
        StatoGara = "FINISHED"
    ElseIf numRisultati > 0 Or precedente = "IN_PROGRESS" Then
        StatoGara = "IN_PROGRESS"
    Else
        StatoGara = "SCHEDULED"
    End If
End Function

' Orario previsto della prima serie di ogni gara (previsione tempi). Vuoto se la
' previsione non e' stata calcolata. Stessa lettura di modPubblicazioneWeb.
Private Function OrariPrevisti() As Object
    Dim d As Object, rs As Object, idLoc As Long, sql As String
    Set d = CreateObject("Scripting.Dictionary")
    Set OrariPrevisti = d
    On Error GoTo Fine
    idLoc = IdLocalitaAperta()
    sql = "SELECT X.IdG, Min(S.InizioPrevisto) AS Ora FROM PTSequenza AS S INNER JOIN (" & _
          "SELECT G.Turno, R.SerieCrono, G.[IdGaraLocalità] AS IdG FROM [GareLocalità] AS G INNER JOIN MeetingIscrizioni AS R " & _
          "ON G.[IdGaraLocalità]=R.[IdGaraLocalità] WHERE G.[IdLocalità]=" & idLoc & " AND R.SerieCrono>0 " & _
          "UNION SELECT G.Turno, R.SerieCrono, G.[IdGaraLocalità] FROM [GareLocalità] AS G INNER JOIN Staffette AS R " & _
          "ON G.[IdGaraLocalità]=R.[IdGaraLocalità] WHERE G.[IdLocalità]=" & idLoc & " AND R.SerieCrono>0" & _
          ") AS X ON (S.Turno=X.Turno) AND (S.SerieCrono=X.SerieCrono) " & _
          "WHERE S.IdManifestazione=" & idLoc & " AND S.Tipo<>'Pausa' AND S.InizioPrevisto Is Not Null GROUP BY X.IdG"
    Set rs = CurrentDb.OpenRecordset(sql, TT_dbOpenSnapshot)
    Do Until rs.EOF
        If IsDate(rs!ora) Then d(CStr(rs!idG)) = Format$(rs!ora, "hh\:nn\:ss")
        rs.MoveNext
    Loop
    rs.Close
Fine:
    If Err.Number <> 0 Then RegistraEvento "modTakeTime.OrariPrevisti", "Previsione tempi non letta: " & Err.Description
End Function


' =============================================================================
'  LETTURA DEI RISULTATI
' =============================================================================

' Risultati validi di una gara. Ogni voce: "json" (per POST), "canc" (per
' DELETE, serve anche da chiave) e "nome" (per gli avvisi).
Private Function LeggiRisultati(ByVal ev As Object) As Collection
    If ev("staffetta") Then
        Set LeggiRisultati = LeggiStaffette(ev)
    Else
        Set LeggiRisultati = LeggiIndividuali(ev)
    End If
End Function

Private Function LeggiIndividuali(ByVal ev As Object) As Collection
    Dim rs As Object, elenco As New Collection, visti As Object, Passaggi As Object
    Dim Atleta As String, Societa As String, Tempo As Long, ris As Object, chiaveP As String, secondaSocieta As String

    Set LeggiIndividuali = elenco
    Set visti = CreateObject("Scripting.Dictionary")
    Set Passaggi = LeggiPassaggi(ev)
    ' DBMeeting: seconda societa' dell'atleta, se c'e', come nella stampa
    secondaSocieta = IIf(ProgrammaMaster(), "Null", "A.Societa2")
    Set rs = CurrentDb.OpenRecordset("SELECT M.CodiceAtleta, M.TempoGara, M.Registrazione, A.Atleta, A.Cognome, A.Nome, A.Sesso, " & _
             "A.AnnoNascita, S.[Società] AS NomeSoc, " & secondaSocieta & " AS NomeSoc2 " & _
             "FROM (MeetingIscrizioni AS M INNER JOIN MeetingAtleti AS A ON M.CodiceAtleta = A.CodiceAtleta) " & _
             "INNER JOIN [Società] AS S ON A.[CodSocietà] = S.[CodSocietà] " & _
             "WHERE M.[IdGaraLocalità] = " & ev("idGL") & " AND M.EsitoGara = " & TT_ESITO_VALIDO & " AND M.TempoGara > 0" & _
             IIf(Len(ev("sessoDb")) > 0, " AND A.Sesso = '" & ev("sessoDb") & "'", "") & _
             " ORDER BY M.TempoGara, M.CodiceAtleta", TT_dbOpenSnapshot)
    Do Until rs.EOF
        Atleta = AtletaJson(rs)
        Societa = Trim$(Nz(rs!NomeSoc2, ""))
        If Len(Societa) = 0 Then Societa = Trim$(Nz(rs!NomeSoc, ""))
        If Len(Atleta) = 0 Or Len(Societa) = 0 Then
            avviso DescrizioneGara(ev) & ", " & Nz(rs!Atleta, rs!CodiceAtleta) & ": manca nome, anno di nascita, sesso o societa'. Non inviato."
        ElseIf visti.Exists(Atleta) Then
            avviso DescrizioneGara(ev) & ", " & rs!Atleta & ": presente due volte, inviato solo il tempo migliore."
        Else
            visti(Atleta) = True
            Tempo = Centesimi(rs!TempoGara)
            chiaveP = rs!CodiceAtleta & IIf(ProgrammaMaster(), "", "|" & Nz(rs!Registrazione, 0))
            Set ris = CreateObject("Scripting.Dictionary")
            ris("nome") = Nz(rs!Atleta, "")
            ris("canc") = "{" & CoppieNome(rs) & "," & Coppia("team_name", Societa) & "}"
            ris("json") = "{" & Atleta & "," & Coppia("team_name", Societa) & "," & Coppia("time", TempoServizio(Tempo)) & _
                          ",""time_steps"":" & PassaggiServizio(Passaggi, chiaveP, Tempo) & "}"
            elenco.Add ris
        End If
        rs.MoveNext
    Loop
    rs.Close
End Function

Private Function LeggiStaffette(ByVal ev As Object) As Collection
    Dim rs As Object, elenco As New Collection, visti As Object, Passaggi As Object
    Dim Societa As String, Tempo As Long, ris As Object, chiaveP As String, atleti As String

    Set LeggiStaffette = elenco
    Set visti = CreateObject("Scripting.Dictionary")
    Set Passaggi = LeggiPassaggi(ev)
    Set rs = CurrentDb.OpenRecordset("SELECT F.*, S.[Società] AS NomeSoc FROM Staffette AS F INNER JOIN [Società] AS S " & _
             "ON F.[CodSocietà] = S.[CodSocietà] WHERE F.[IdGaraLocalità] = " & ev("idGL") & _
             " AND Nz(F.Sesso,'') = '" & ev("sessoDb") & "' AND Nz(F.CategoriaStaffetta,'') = '" & Replace(ev("catStaffetta"), "'", "''") & "'" & _
             " AND F.EsitoGara = " & TT_ESITO_VALIDO & " AND F.TempoStaffetta > 0 ORDER BY F.TempoStaffetta, F.Registrazione", TT_dbOpenSnapshot)
    Do Until rs.EOF
        Societa = Trim$(Nz(rs!NomeSoc, ""))
        If visti.Exists(UCase$(Societa)) Then
            ' limite del servizio: una sola squadra per societa' in ogni gara
            avviso DescrizioneGara(ev) & ", " & Societa & ": piu' squadre nella stessa categoria, inviata solo la piu' veloce."
        Else
            atleti = FrazionistiJson(rs)
            If Len(atleti) = 0 Or Len(Societa) = 0 Then
                avviso DescrizioneGara(ev) & ", " & Societa & ": nessun frazionista valido. Staffetta non inviata."
            Else
                visti(UCase$(Societa)) = True
                Tempo = Centesimi(rs!TempoStaffetta)
                ' passaggi della piastra; se mancano, i tre cambi scritti a mano
                chiaveP = rs.Fields("CodSocietà").Value & "|" & Nz(rs!Registrazione, 0)
                If Not Passaggi.Exists(chiaveP) And Nz(rs!Passaggio1, 0) > 0 And Nz(rs!Passaggio2, 0) > 0 And Nz(rs!Passaggio3, 0) > 0 Then
                    Passaggi(chiaveP) = Centesimi(rs!Passaggio1) & "," & Centesimi(rs!Passaggio2) & "," & Centesimi(rs!Passaggio3)
                End If
                Set ris = CreateObject("Scripting.Dictionary")
                ris("nome") = Societa
                ris("canc") = "{" & Coppia("team_name", Societa) & "}"
                ris("json") = "{" & Coppia("team_name", Societa) & "," & Coppia("time", TempoServizio(Tempo)) & _
                              ",""time_steps"":" & PassaggiServizio(Passaggi, chiaveP, Tempo) & ",""athletes"":[" & atleti & "]}"
                elenco.Add ris
            End If
        End If
        rs.MoveNext
    Loop
    rs.Close
End Function

' I frazionisti in ordine di nuotata. L'atleta fittizio delle squadre
' incomplete (DimCodici.CodiceFittizio) e quelli senza dati si saltano.
Private Function FrazionistiJson(ByVal rsStaffetta As Object) As String
    Dim i As Integer, Codice As String, fittizio As String, rs As Object, uno As String, visti As Object
    Set visti = CreateObject("Scripting.Dictionary")
    fittizio = Nz(DLookup("CodiceFittizio", "DimCodici"), "")
    For i = 1 To 4
        Codice = Nz(rsStaffetta.Fields("CodiceAtleta" & i).Value, "")
        If Len(Codice) > 0 And Codice <> fittizio Then
            Set rs = CurrentDb.OpenRecordset("SELECT Atleta, Cognome, Nome, Sesso, AnnoNascita FROM MeetingAtleti WHERE CodiceAtleta = '" & _
                                             Replace(Codice, "'", "''") & "'", TT_dbOpenSnapshot)
            If Not rs.EOF Then
                uno = AtletaJson(rs)
                If Len(uno) > 0 And Not visti.Exists(uno) Then
                    visti(uno) = True
                    FrazionistiJson = FrazionistiJson & IIf(Len(FrazionistiJson) > 0, ",", "") & "{" & uno & "}"
                End If
            End If
            rs.Close
        End If
    Next i
End Function

' "athlete_name":...,"athlete_year":...,"athlete_sex":...  oppure "" se un dato
' obbligatorio manca (il servizio rifiuterebbe tutta la gara).
Private Function AtletaJson(ByVal rs As Object) As String
    Dim Sesso As String, anno As Long
    Sesso = UCase$(Trim$(Nz(rs!Sesso, "")))
    anno = Val(Nz(rs!AnnoNascita, 0))
    If (Sesso <> "F" And Sesso <> "M") Or anno < 1800 Or anno > 2200 Then Exit Function
    If Len(NomeAtleta(rs)) = 0 Then Exit Function
    AtletaJson = CoppieNome(rs) & "," & Coppia("athlete_sex", Sesso)
End Function

Private Function CoppieNome(ByVal rs As Object) As String
    CoppieNome = Coppia("athlete_name", NomeAtleta(rs)) & ",""athlete_year"":" & Val(Nz(rs!AnnoNascita, 0))
End Function

' COGNOME NOME in maiuscolo.
Private Function NomeAtleta(ByVal rs As Object) As String
    If Len(Trim$(Nz(rs!Cognome, ""))) > 0 And Len(Trim$(Nz(rs!Nome, ""))) > 0 Then
        NomeAtleta = UCase$(Trim$(rs!Cognome) & " " & Trim$(rs!Nome))
    Else
        NomeAtleta = UCase$(Trim$(Nz(rs!Atleta, "")))
    End If
End Function

' Passaggi di tutta la gara in un dizionario: chiave atleta (o societa') ->
' elenco di centesimi separati da virgola. Passaggi.Tempo e' il tempo
' progressivo "mm.ss.cc". La Registrazione entra nella chiave come fa
' qryPassaggio: sempre per le staffette, per le individuali solo in DBMeeting.
Private Function LeggiPassaggi(ByVal ev As Object) As Object
    Dim d As Object, rs As Object, chiave As String, c As Long
    Set d = CreateObject("Scripting.Dictionary")
    Set LeggiPassaggi = d
    Set rs = CurrentDb.OpenRecordset("SELECT CodiceAtleta, Registrazione, Tempo FROM Passaggi WHERE [IdGaraLocalità] = " & ev("idGL") & _
                                     " ORDER BY CodiceAtleta, Registrazione, Distanza, NumPassaggio", TT_dbOpenSnapshot)
    Do Until rs.EOF
        c = CentesimiDaTesto(Nz(rs!Tempo, ""))
        If c > 0 Then
            chiave = Nz(rs!CodiceAtleta, "") & IIf(ev("staffetta") Or Not ProgrammaMaster(), "|" & Nz(rs!Registrazione, 0), "")
            If d.Exists(chiave) Then d(chiave) = d(chiave) & "," & c Else d(chiave) = CStr(c)
        End If
        rs.MoveNext
    Loop
    rs.Close
End Function

' Elenco JSON dei passaggi, sempre crescenti e chiusi dal tempo finale; i valori
' fuori ordine (piastra non toccata) si saltano. [] se non ce ne sono.
Private Function PassaggiServizio(ByVal Passaggi As Object, ByVal chiave As String, ByVal finale As Long) As String
    Dim voce As Variant, precedente As Long, testo As String
    If Passaggi.Exists(chiave) Then
        For Each voce In Split(Passaggi(chiave), ",")
            If CLng(voce) > precedente And CLng(voce) < finale Then
                testo = testo & TestoTT(TempoServizio(CLng(voce))) & ","
                precedente = CLng(voce)
            End If
        Next voce
        If Len(testo) > 0 Then testo = testo & TestoTT(TempoServizio(finale))
    End If
    PassaggiServizio = "[" & testo & "]"
End Function


' =============================================================================
'  TRADUZIONI NEL FORMATO DEL SERVIZIO
' =============================================================================

' "200SL" -> "200 Stile Libero" ; "4X100MX" -> "4x100 Misti". Codici non
' riconosciuti: la descrizione della tabella Distanze.
Private Function StileServizio(ByVal IdGara As String, ByVal Descrizione As String) As String
    Dim g As String, i As Long, Stile As String
    g = UCase$(Trim$(IdGara))
    i = 1
    Do While i <= Len(g)
        If InStr("0123456789X", mID$(g, i, 1)) = 0 Then Exit Do
        i = i + 1
    Loop
    Select Case mID$(g, i)
        Case "SL": Stile = "Stile Libero"
        Case "DO", "DS": Stile = "Dorso"
        Case "RA": Stile = "Rana"
        Case "FA", "DF", "FF": Stile = "Farfalla"
        Case "MX", "MI", "MS": Stile = "Misti"
    End Select
    If i > 1 And Len(Stile) > 0 Then
        StileServizio = LCase$(Left$(g, i - 1)) & " " & Stile
    Else
        StileServizio = Trim$(Replace(Descrizione, "Staffetta", "", , , vbTextCompare))
        If Len(StileServizio) = 0 Then StileServizio = g
    End If
End Function

' LivelloGara -> type
Private Function TipoServizio(ByVal Livello As String) As String
    Select Case UCase$(Left$(Livello, 1))
        Case "S": TipoServizio = "SEMIFINALI"
        Case "F": TipoServizio = "FINALI"
        Case "G": TipoServizio = "SPAREGGIO"
        Case "D": TipoServizio = TT_TIPO_SERIE
        Case Else: TipoServizio = "BATTERIE"
    End Select
End Function

' Categoria di una gara individuale. In DBMeeting la danno le funzioni di
' modCategorie, chiamate con Eval perche' in DBMaster non esistono.
Private Function CategoriaGara(ByVal idGL As Long) As String
    Dim t As String
    If ProgrammaMaster() Then CategoriaGara = TT_CATEGORIA_MASTER: Exit Function
    On Error Resume Next
    If Eval("CatCodiceGara(" & idGL & ")") = "D" Then
        t = Nz(Eval("CatTitoloGara(" & idGL & ")"), "")          ' gara raggruppata: "-R-J-S-"
        If Left$(t, 1) = "-" Then t = mID$(t, 2)
        If Right$(t, 1) = "-" Then t = Left$(t, Len(t) - 1)
    Else
        t = Nz(Eval("CatDescGara(" & idGL & ", 2)"), "")
    End If
    CategoriaGara = Left$(IIf(Len(Trim$(t)) > 0, Trim$(t), "Assoluti"), 100)
End Function

' Descrizione di una categoria di staffetta (tabella DescCategorie).
Private Function DescrizioneCategoria(ByVal Codice As String) As String
    On Error Resume Next
    DescrizioneCategoria = Trim$(Nz(DLookup("DescCategoria", "DescCategorie", "Categoria='" & Replace(Codice, "'", "''") & "'"), ""))
    If Len(DescrizioneCategoria) = 0 Then DescrizioneCategoria = IIf(Len(Codice) > 0, Codice, "Assoluti")
    DescrizioneCategoria = Left$(DescrizioneCategoria, 100)
End Function

Private Function NomePeriodo(ByVal p As String) As String
    Select Case UCase$(Left$(p, 1))
        Case "M": NomePeriodo = " - Mattina"
        Case "P": NomePeriodo = " - Pomeriggio"
        Case "S": NomePeriodo = " - Sera"
    End Select
End Function

' Secondi con decimali -> centesimi interi (evita gli errori di arrotondamento
' del tipo Single).
Private Function Centesimi(ByVal secondi As Variant) As Long
    Centesimi = Int(CDbl(secondi) * 100 + 0.5)
End Function

' "03.47.84" (o con spazi, due punti, ore davanti) -> 22784; 0 se non e' un tempo.
Private Function CentesimiDaTesto(ByVal t As String) As Long
    Dim parti() As String, i As Long, Totale As Long
    t = Replace(Replace(Replace(Trim$(t), " ", "."), ":", "."), ",", ".")
    If Len(t) = 0 Then Exit Function
    parti = Split(t, ".")
    If UBound(parti) < 1 Or UBound(parti) > 3 Then Exit Function
    For i = 0 To UBound(parti)
        If Not IsNumeric(parti(i)) Then Exit Function
    Next i
    For i = 0 To UBound(parti) - 1
        Totale = Totale * 60 + CLng(parti(i))
    Next i
    CentesimiDaTesto = Totale * 100 + CLng(Left$(parti(UBound(parti)) & "0", 2))
End Function

' 5842 -> "58.42" ; 6215 -> "1:02.15" ; 372345 -> "01:02:03.45"
Private Function TempoServizio(ByVal c As Long) As String
    Dim secondi As Long, coda As String
    secondi = c \ 100
    coda = Format$(secondi Mod 60, "00") & "." & Format$(c Mod 100, "00")
    If secondi >= 3600 Then
        TempoServizio = Format$(secondi \ 3600, "00") & ":" & Format$((secondi \ 60) Mod 60, "00") & ":" & coda
    ElseIf secondi >= 60 Then
        TempoServizio = (secondi \ 60) & ":" & coda
    Else
        TempoServizio = coda
    End If
End Function

' Data e ora con lo scarto dall'ora di Greenwich: 2026-10-15T09:30:00+02:00
Private Function OrarioIso(ByVal d As Date) As String
    OrarioIso = Format$(d, "yyyy\-mm\-dd\Thh\:nn\:ss") & IIf(OraLegale(d), "+02:00", "+01:00")
End Function

' Ora legale italiana: dalle 2 dell'ultima domenica di marzo alle 3
' dell'ultima domenica di ottobre.
Private Function OraLegale(ByVal d As Date) As Boolean
    OraLegale = (d >= UltimaDomenica(Year(d), 3) + TimeSerial(2, 0, 0)) And (d < UltimaDomenica(Year(d), 10) + TimeSerial(3, 0, 0))
End Function

Private Function UltimaDomenica(ByVal anno As Integer, ByVal mese As Integer) As Date
    Dim fineMese As Date
    fineMese = DateSerial(anno, mese + 1, 0)
    UltimaDomenica = fineMese - (Weekday(fineMese, vbSunday) - 1)
End Function

' name, location e date di un giorno di gara.
Private Function IntestazioneGiorno(ByVal giorno As String) As String
    IntestazioneGiorno = Coppia("name", LeggiIni("Manifestazione", "Nome")) & "," & _
                         Coppia("location", LeggiIni("Manifestazione", "Luogo")) & "," & Coppia("date", giorno)
End Function

Private Function DescrizioneGara(ByVal ev As Object) As String
    DescrizioneGara = ev("sessione") & " gara " & ev("gara") & " " & ev("stile") & " " & ev("genere") & " " & ev("categoria")
End Function


' =============================================================================
'  COLLEGAMENTO
' =============================================================================

' Una richiesta al servizio. Restituisce il codice HTTP, 0 se la rete non
' risponde, -1 se la chiave non e' configurata.
Private Function ChiamaServizio(ByVal metodo As String, ByVal Percorso As String, ByVal Corpo As String, ByRef risposta As String) As Long
    Dim http As Object, Indirizzo As String, utente As String, chiave As String, cartella As String
    risposta = ""
    If Not LeggiCredenzialiFtp(TT_PROFILO, Indirizzo, utente, chiave, cartella) Or Len(chiave) = 0 Then ChiamaServizio = -1: Exit Function
    If Right$(Indirizzo, 1) = "/" Then Indirizzo = Left$(Indirizzo, Len(Indirizzo) - 1)
    ' la chiave non deve viaggiare in chiaro (http solo per prove sullo stesso PC)
    If LCase$(Left$(Indirizzo, 8)) <> "https://" And LCase$(Left$(Indirizzo, 17)) <> "http://127.0.0.1:" Then
        risposta = "L'indirizzo deve iniziare con https://"
        ChiamaServizio = -1
        Exit Function
    End If
    On Error GoTo rete
    Set http = CreateObject("MSXML2.ServerXMLHTTP.6.0")
    http.setTimeouts TT_ATTESA_DNS, TT_ATTESA_COLLEGAMENTO, TT_ATTESA_INVIO, TT_ATTESA_RISPOSTA
    http.Open metodo, Indirizzo & Percorso, False
    http.setRequestHeader "Content-Type", "application/json"
    http.setRequestHeader "X-Timing-API-Key", chiave
    http.send Corpo                                 ' solo caratteri ASCII (vedi TestoTT)
    ChiamaServizio = http.Status
    risposta = Left$(http.responseText, 4000)
    If ChiamaServizio >= 400 And ChiamaServizio <> 404 Then
        RegistraEvento "modTakeTime.ChiamaServizio", metodo & " " & Percorso & ": HTTP " & ChiamaServizio & " " & Left$(risposta, 500) & _
                       " | X-Request-ID " & IntestazioneRisposta(http, "X-Request-ID")
    End If
    Exit Function
rete:
    risposta = Trim$(Replace(Err.Description, vbCrLf, " "))
    ChiamaServizio = 0
End Function

Private Function IntestazioneRisposta(ByVal http As Object, ByVal Nome As String) As String
    On Error Resume Next
    IntestazioneRisposta = http.getResponseHeader(Nome)
End Function

Private Function TipoErrore(ByVal Codice As Long) As Integer
    Select Case Codice
        Case 200 To 299: TipoErrore = TT_OK
        Case -1, 401, 403: TipoErrore = TT_ERR_CHIAVE
        Case 0, 408, 429, 500 To 599: TipoErrore = TT_ERR_RETE
        Case Else: TipoErrore = TT_ERR_DATI
    End Select
End Function

Private Function descrizioneErrore(ByVal Codice As Long, ByVal risposta As String) As String
    Select Case Codice
        Case -1: descrizioneErrore = IIf(Len(risposta) > 0, risposta, "Chiave non configurata: ImpostaCredenzialiFtp """ & TT_PROFILO & """.")
        Case 0: descrizioneErrore = "Il servizio non risponde (" & risposta & ")."
        Case 401: descrizioneErrore = "Chiave non valida (401)."
        Case 403: descrizioneErrore = "La chiave non ha i permessi necessari (403)."
        Case 429: descrizioneErrore = "Troppe richieste (429)."
        Case 500 To 599: descrizioneErrore = "Servizio momentaneamente non disponibile (" & Codice & ")."
        Case Else: descrizioneErrore = "HTTP " & Codice & " " & Left$(risposta, 300)
    End Select
End Function

' Posizione (da 0) del risultato rifiutato: "result_index":3 oppure, negli
' errori di validazione, "loc":["body","results",3,...]. -1 se non indicata.
Private Function PosizioneRifiutata(ByVal risposta As String) As Long
    Dim t As String, p As Long, marca As Variant
    PosizioneRifiutata = -1
    t = Replace(Replace(risposta, " ", ""), vbLf, "")
    For Each marca In Array("""result_index"":", """results"",")
        p = InStr(1, t, marca, vbBinaryCompare)
        If p > 0 Then
            If mID$(t, p + Len(marca), 1) Like "#" Then PosizioneRifiutata = Val(mID$(t, p + Len(marca), 6)): Exit Function
        End If
    Next marca
End Function

Private Function ReteInPausa() As Boolean
    If mUltimoErroreRete > 0 Then ReteInPausa = (DateDiff("s", mUltimoErroreRete, Now) < TT_PAUSA_RETE)
End Function

' Controlli comuni prima di un invio.
Private Function Pronto(ByVal silenzioso As Boolean) As Boolean
    Pronto = TakeTimeAttivo()
    If Not Pronto And Not silenzioso Then
        MsgBox IIf(IdLocalitaAperta() = 0, "Aprire prima la manifestazione.", _
               "L'invio a Take Time non e' acceso per questa manifestazione: usare TakeTimeAttivaDisattiva."), vbExclamation, "Take Time"
    End If
End Function


' =============================================================================
'  JSON
' =============================================================================

Private Function Coppia(ByVal chiave As String, ByVal valore As String) As String
    Coppia = """" & chiave & """:" & TestoTT(valore)
End Function

' Testo JSON con i soli caratteri ASCII: accenti e simboli diventano \uXXXX,
' cosi' la codifica del PC non conta.
Private Function TestoTT(ByVal s As String) As String
    Dim i As Long, c As Long, r As String
    For i = 1 To Len(s)
        c = AscW(mID$(s, i, 1)) And &HFFFF&
        If c = 34 Or c = 92 Then
            r = r & "\" & ChrW$(c)
        ElseIf c < 32 Then
            r = r & " "
        ElseIf c > 126 Then
            r = r & "\u" & Right$("000" & Hex$(c), 4)
        Else
            r = r & ChrW$(c)
        End If
    Next i
    TestoTT = """" & r & """"
End Function


' =============================================================================
'  MANIFESTAZIONE APERTA, FILE LOCALI, AVVISI
' =============================================================================

Private Function ProgrammaMaster() As Boolean
    ProgrammaMaster = (NOME_APPLICATIVO = "DBMaster")
End Function

' IdLocalità della manifestazione aperta, 0 se non ce n'e'.
Private Function IdLocalitaAperta() As Long
    On Error Resume Next
    If CurrentProject.AllForms("LocalitàDati").IsLoaded Then IdLocalitaAperta = Nz(Forms("LocalitàDati").Controls("IdLocalità").Value, 0)
End Function

Private Function DatoLocalita(ByVal campo As String) As String
    DatoLocalita = Nz(DLookup("[" & campo & "]", "[Località]", "[IdLocalità]=" & IdLocalitaAperta()), "")
End Function

' Data del primo turno, "" se non ci sono turni con data.
Private Function PrimoGiorno() As String
    Dim d As Variant
    d = DMin("DataI", "[LocalitàTurni]", "[IdLocalità]=" & IdLocalitaAperta())
    If IsDate(d) Then PrimoGiorno = Format$(d, "yyyy\-mm\-dd")
End Function

Private Function PrimaRiga(ByVal s As String) As String
    Dim voce As Variant
    For Each voce In Split(Replace(s, vbCr, vbLf), vbLf)
        If Len(Trim$(voce)) > 0 Then PrimaRiga = Trim$(voce): Exit Function
    Next voce
End Function

' Come fa il servizio: niente parentesi, spazi singoli.
Private Function PulisciNome(ByVal s As String) As String
    s = Trim$(Replace(Replace(Replace(Replace(s, "(", " "), ")", " "), vbCr, " "), vbLf, " "))
    Do While InStr(s, "  ") > 0
        s = Replace(s, "  ", " ")
    Loop
    PulisciNome = s
End Function

Private Function SoloAlfanumerici(ByVal s As String) As String
    Dim i As Long
    For i = 1 To Len(s)
        If mID$(s, i, 1) Like "[0-9A-Za-z]" Then SoloAlfanumerici = SoloAlfanumerici & mID$(s, i, 1)
    Next i
End Function

' Il comitato fa parte del nome: FIN e UISP hanno backend diversi, con gli
' stessi numeri di manifestazione.
Private Function CartellaTT() As String
    Dim Comitato As String
    On Error Resume Next
    Comitato = LCase$(Nz(Forms("inizio").Controls("Comitato").Value, ""))
    On Error GoTo 0
    CartellaTT = PercorsoDatabase & "AppoggioFile\taketime\" & IIf(Len(Comitato) > 0, SoloAlfanumerici(Comitato), "dati") & "_" & IdLocalitaAperta() & "\"
End Function

Private Sub CreaCartellaTT(ByVal cartella As String)
    If Right$(cartella, 1) = "\" Then cartella = Left$(cartella, Len(cartella) - 1)
    If Len(cartella) < 3 Then Exit Sub
    If Len(Dir(cartella, vbDirectory)) > 0 Then Exit Sub
    CreaCartellaTT Left$(cartella, InStrRev(cartella, "\"))
    MkDir cartella
End Sub

' Mette da parte la cartella di una manifestazione precedente (non cancella).
Private Sub ArchiviaCartella()
    Dim cartella As String
    cartella = Left$(CartellaTT(), Len(CartellaTT()) - 1)
    Name cartella As cartella & "_vecchia_" & Format$(Now, "yyyymmddhhnnss")
End Sub

Private Function LeggiIni(ByVal sezione As String, ByVal chiave As String) As String
    Dim buffer As String, n As Long
    buffer = String$(1024, vbNullChar)
    n = IniLeggiTT(sezione, chiave, "", buffer, Len(buffer), CartellaTT() & "scambio.ini")
    LeggiIni = Left$(buffer, n)
End Function

Private Sub ScriviIni(ByVal sezione As String, ByVal chiave As String, ByVal valore As String)
    If IniScriviTT(sezione, chiave, valore, CartellaTT() & "scambio.ini") = 0 Then
        Err.Raise vbObjectError + 513, "modTakeTime", "Impossibile scrivere " & CartellaTT() & "scambio.ini"
    End If
End Sub

' Ultimo invio riuscito di una gara: riga 1 identita', riga 2 risultati
' inviati, righe seguenti una per risultato (testo per cancellarlo).
Private Sub LeggiUltimoInvio(ByVal chiave As String, ByRef Intestazione As String, ByRef impronta As String, ByRef elenco As Object)
    Dim NomeFile As String, canale As Integer, riga As String
    Set elenco = CreateObject("Scripting.Dictionary")
    Intestazione = "": impronta = ""
    NomeFile = CartellaTT() & chiave & ".txt"
    If Len(Dir(NomeFile)) = 0 Then Exit Sub
    canale = FreeFile
    Open NomeFile For Input As #canale
    If Not EOF(canale) Then Line Input #canale, Intestazione
    If Not EOF(canale) Then Line Input #canale, impronta
    Do Until EOF(canale)
        Line Input #canale, riga
        If Len(riga) > 0 Then elenco(riga) = True
    Loop
    Close #canale
End Sub

Private Sub ScriviUltimoInvio(ByVal chiave As String, ByVal Intestazione As String, ByVal impronta As String, ByVal elenco As Object)
    Dim canale As Integer, voce As Variant
    canale = FreeFile
    Open CartellaTT() & chiave & ".txt" For Output As #canale
    Print #canale, Intestazione
    Print #canale, impronta
    For Each voce In elenco.Keys
        Print #canale, voce
    Next voce
    Close #canale
End Sub

Private Sub avviso(ByVal testo As String)
    If mAvvisi Is Nothing Then Set mAvvisi = New Collection
    mAvvisi.Add testo
End Sub

Private Sub ScriviAvvisi()
    Dim voce As Variant
    If mAvvisi Is Nothing Then Exit Sub
    For Each voce In mAvvisi
        RegistraEvento "modTakeTime", CStr(voce)
    Next voce
End Sub

' I primi avvisi, per il messaggio finale delle funzioni da menu.
Private Function TestoAvvisi() As String
    Dim i As Long
    If mAvvisi Is Nothing Then Exit Function
    If mAvvisi.Count = 0 Then Exit Function
    TestoAvvisi = vbCrLf & vbCrLf & "Da controllare (" & mAvvisi.Count & "):"
    For i = 1 To mAvvisi.Count
        If i > 8 Then TestoAvvisi = TestoAvvisi & vbCrLf & "... il resto e' nel registro (cartella Log).": Exit For
        TestoAvvisi = TestoAvvisi & vbCrLf & "- " & mAvvisi(i)
    Next i
End Function

' Sempre nel registro; a video il primo errore della sessione, o sempre se
' la funzione e' stata lanciata da menu.
Private Sub Segnala(ByVal procedura As String, ByVal Descrizione As String, Optional ByVal sempre As Boolean = False)
    RegistraEvento "modTakeTime." & procedura, Descrizione
    If sempre Or Not mErroreGiaSegnalato Then
        mErroreGiaSegnalato = True
        MsgBox "Invio a Take Time: problema." & vbCrLf & vbCrLf & Descrizione & vbCrLf & vbCrLf & _
               "La gestione della gara NON e' interessata. Durante gli invii automatici" & vbCrLf & _
               "gli errori successivi vanno solo nel registro (cartella Log).", vbExclamation, "Take Time"
    End If
End Sub
