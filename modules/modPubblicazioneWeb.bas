Attribute VB_Name = "modPubblicazioneWeb"
Option Compare Database
Option Explicit
' =============================================================================
' modPubblicazioneWeb  (DBMaster, creato il 19/12/2026 come copia adattata
' del modulo omonimo di DBMeeting, collaudato per la Coppa Brema)
'
' NUOVA PUBBLICAZIONE DEI RISULTATI ONLINE (v2), al posto di quella classica
' -----------------------------------------------------------------------------
' rev. 27/12/2026 (Fabio), FIN e UISP: con la v2 accesa della pubblicazione
' classica resta SOLO la pagina <codice>.htm (indirizzo standard del comitato),
' con il collegamento alla nuova pagina. Le altre pagine classiche
' (<codice>_tNN.htm, <codice>_classificasocieta.htm, ..._combinataN.htm) non si
' creano ne' si caricano piu': vedi SoloPubblicazioneV2 qui sotto.
' Con la v2 spenta la pubblicazione classica funziona come prima.
' Quando la v2 e' accesa per la manifestazione aperta, a ogni stampa dei
' risultati questo modulo scrive dei piccoli file di dati e li carica
' via FTP in una cartella SOLO di DBMaster, con una sottocartella per ogni
' manifestazione (nome scelto all'accensione, es. livorno-12-12-2026): cosi'
' le gare successive nello stesso luogo NON sovrascrivono le precedenti, e
' si tolgono dal sito solo quando lo si decide.
'
'   In locale (sotto PercorsoDatabase)       Sul sito
'   AppoggioFile\web\dbmaster\              /dbmaster/
'     asset_risultati_v2\ris.css, ris.js      /dbmaster/asset_risultati_v2/
'     asset_risultati_v2\guscio.htm (modello della pagina, non va sul sito)
'     <cartella gara>\index.htm               /dbmaster/<cartella gara>/index.htm
'     <cartella gara>\meeting.js              titolo, turni, elenco gare
'     <cartella gara>\tTT-gGG-....js          risultati di una gara (un file per sesso)
'     <cartella gara>\cl_combinataN.js        classifiche combinate a punti (N = 1-5)
'     <cartella gara>\cl_societa.js           classifica societa' (master)
'     <cartella gara>\cl_societa_agonisti.js, cl_societa_performance.js
' I tre file di asset_risultati_v2 sono GLI STESSI di DBMeeting (stessa
' pagina, stesso motore ris.js): se si aggiornano, copiarli in tutte e due.
'
' Indirizzo da dare ai partecipanti (anche come QR code):
'   http://<sito>/dbmaster/<cartella gara>/
' La pagina index.htm non cambia mai: e' ris.js (nel browser) che legge i file
' dati e disegna indice, gare, categorie, batterie, classifica assoluta e ricerca.
' Anteprima senza internet: aprire con il browser il file
'   AppoggioFile\web\dbmaster\<cartella gara>\index.htm
'
' DIFFERENZE DA DBMEETING (dati dei master)
'   - IndiceGare ha una riga per gara e sesso (niente categoria): ogni file
'     gara contiene tutte le categorie (M25, M30, ... o fasce delle staffette),
'     che nella pagina diventano i gruppi della scheda "Per categoria";
'   - i dati arrivano da QryEsportaRisultatiWeb -> qryStampaRisultatiWeb
'     (campi Società, DescGara, DescCategoria, PunteggioTxt, DescPrimatoTxt);
'   - la classifica societa' e' quella di DBMaster (fasce, gare disputate e
'     media), pubblicata solo se la manifestazione ha "Classifica societa'
'     sul web" (Località.ClSocietaWeb), come la classica.
'
' INTERRUTTORE E NOME DELLA CARTELLA (per manifestazione)
'   File di testo AppoggioFile\web\dbmaster\pubblicazioni_v2.ini, una
'   sezione per manifestazione:
'       [FIN_123]               (comitato + IdLocalità: FIN e UISP hanno archivi
'                               distinti e possono usare gli stessi numeri)
'       Cartella=livorno-12-12-2026
'       Attiva=1                (1 = accesa, 0 = spenta)
'       Modificata=19/12/2026 10:45:00
'   Si puo' leggere e, in emergenza, correggere con il Blocco note.
'   Non e' nel backend (nessuna modifica alla struttura dei dati di gara) e
'   non e' una tabella del front-end: il Merge build di Version Control
'   cancella le tabelle locali che non sono nell'export (successo in DBMeeting).
'   Si gestisce con la funzione AttivaDisattivaPubblicazioneWebV2 (da menu),
'   che propone come nome luogo-data inizio (es. livorno-12-12-2026): si puo'
'   aggiungere l'impianto (livorno-bastia-12-12-2026).
'
' FUNZIONI DA MENU (Azione  =NomeFunzione())
'   AttivaDisattivaPubblicazioneWebV2   accende/spegne la v2 della manifestazione aperta
'   InviaRisorseWebV2                   ricarica ris.css e ris.js sul sito (manutenzione)
'   AzzeraPubblicazioneWebV2            azzera i risultati online (classica + v2) di
'                                       UNA gara (turno-gara) o di TUTTE, es. dopo
'                                       le prove; ricarica pagine dei turni e indice
'   CreaIndiceOnline                    come il pulsante "Risultati online" di
'                                       ImpostaLocalitàMeeting (indice classico + v2)
'
'   PubblicaBatterieProvvisorie         pubblica come PROVVISORIE le batterie gia'
'                                       disputate di tutte le gare in corso (dal
'                                       27/12/2026; per la sola gara aperta c'e' il
'                                       pulsante "Batterie online" delle maschere)
'
' SEQUENZA IN GARA (27/12/2026): aprire la manifestazione, accendere la
' pubblicazione (AttivaDisattivaPubblicazioneWebV2: invia da sola grafica e
' indice), poi solo batterie e stampe. CreaIndiceOnline si rilancia quando
' cambiano il programma gare o la previsione tempi. Le caselle "risultati web"
' delle maschere decidono, come prima, se si pubblica ogni stampa.
'
' CAMBIO DI PC: sul nuovo PC, collegato allo stesso archivio, basta accendere la
' pubblicazione con LO STESSO nome di cartella: i file delle gare gia' online si
' riprendono dal sito (sezione DATI LOCALI). Si pubblica da un PC per volta; per
' tornare al primo, li' spegnere e riaccendere.
'
' AGGANCI NEL RESTO DEL PROGRAMMA (tutti con "If PubblicazioneV2Attiva()";
' dove c'e' "If Not SoloPubblicazioneV2()" si salta la parte classica)
'   Nuoto.trasferisciRisultatiWeb -> PubblicaGareV2      (stampa risultati)
'   Nuoto.CreaIndiceGare          -> PreparaPubblicazioneV2 (indice online)
'   Nuoto.IndiceTurniHtml         -> LinkPubblicazioneV2Html (link nell'indice classico)
'   Nuoto.ClassificaSocietaWeb    -> PubblicaClassificaSocietaV2
'
'   modAzioniRisultati.AzioneBatterieOnline -> PubblicaBatterieProvvisorie
'
' ERRORI: un problema della v2 non deve mai fermare la gara. Ogni errore va
' nel registro (modErrori.RegistraEvento) e in un messaggio. Dal 27/12/2026 il
' messaggio compare OGNI volta: non essendoci piu' le pagine classiche, un
' invio non riuscito va ripetuto (ristampare la gara o rifare l'indice).
'
' Codifica: i file dati sono scritti con Print # (ANSI, windows-1252); la
' pagina lo dichiara (charsetDati) e gli accenti restano giusti.
' Solo late binding (Scripting.Dictionary con CreateObject), costanti DAO da
' modLateBindingCompat (dbOpenSnapshot).
' =============================================================================

' File con interruttore e nome della cartella per manifestazione (nella
' cartella locale del programma, vedi intestazione).
Private Const FILE_IMPOSTAZIONI As String = "pubblicazioni_v2.ini"
' Cartella del programma, uguale in locale (sotto AppoggioFile\web) e sul sito.
' (in DBMeeting e' "dbmeeting": le due applicazioni non si mescolano)
Private Const CARTELLA_PROGRAMMA As String = "dbmaster"
' Cartella delle risorse fisse (dentro la cartella del programma).
Private Const CARTELLA_RISORSE As String = "asset_risultati_v2"
' Modello della pagina guscio (dentro la cartella delle risorse locali).
Private Const FILE_MODELLO_GUSCIO As String = "guscio.htm"
' Codici di EsitoGara usati dalle batterie provvisorie. ATTENZIONE: in DBMaster
' assente = 2 (1 valida, 2 assente, 3 squalificato, 4 ritirato, tabella
' DescrizioneValidità); in DBMeeting assente = 4. Non copiare il valore
' da un programma all'altro.
Private Const ESITO_ASSENTE As Integer = 2
Private Const ESITO_SQUALIFICATO As Integer = 3
' Codice dell'atleta "non indicato" nelle staffette (come cmdCreaStaffetteRigaAtleti).
Private Const ATLETA_NON_INDICATO As String = "000000"

' True dopo il primo messaggio d'errore della sessione: i successivi vanno
' solo nel registro, per non interrompere di continuo chi stampa i risultati.
Private mErroreGiaSegnalato As Boolean

' Recupero dei file dal sito (sezione DATI LOCALI, 27/12/2026).
Private mSitoControllato As String     ' cartella gia' confrontata col sito in questa sessione
Private mRiallinea As Boolean          ' True = appena accesa: riprendere i file dal sito anche se ci sono
Private mRecuperoRinviato As Date      ' ultima volta che si e' risposto No (non richiedere subito)
Private mIndiceInviato As Boolean      ' True se l'ultimo indice v2 e' arrivato sul sito

' Funzioni di Windows per leggere e scrivere i file .ini (come modPercorsi).
' Private: non si scontrano con altre dichiarazioni.
#If VBA7 Then
    Private Declare PtrSafe Function IniLeggiV2 Lib "kernel32" Alias "GetPrivateProfileStringA" ( _
        ByVal lpAppName As String, ByVal lpKeyName As String, ByVal lpDefault As String, _
        ByVal lpReturnedString As String, ByVal nSize As Long, ByVal lpFileName As String) As Long
    Private Declare PtrSafe Function IniScriviV2 Lib "kernel32" Alias "WritePrivateProfileStringA" ( _
        ByVal lpAppName As String, ByVal lpKeyName As String, ByVal lpString As String, _
        ByVal lpFileName As String) As Long
#Else
    Private Declare Function IniLeggiV2 Lib "kernel32" Alias "GetPrivateProfileStringA" ( _
        ByVal lpAppName As String, ByVal lpKeyName As String, ByVal lpDefault As String, _
        ByVal lpReturnedString As String, ByVal nSize As Long, ByVal lpFileName As String) As Long
    Private Declare Function IniScriviV2 Lib "kernel32" Alias "WritePrivateProfileStringA" ( _
        ByVal lpAppName As String, ByVal lpKeyName As String, ByVal lpString As String, _
        ByVal lpFileName As String) As Long
#End If


' =============================================================================
'  INTERRUTTORE
' =============================================================================

' True se la nuova pubblicazione e' accesa per la manifestazione aperta
' (sezione del file pubblicazioni_v2.ini con Attiva=1 e una cartella).
' Senza manifestazione aperta restituisce False.
Public Function PubblicazioneV2Attiva() As Boolean
    On Error Resume Next
    PubblicazioneV2Attiva = (Len(CartellaGara()) > 0)
End Function

' True se online va SOLO la nuova pubblicazione (v2), senza le pagine del
' vecchio formato (decisione di Fabio, 27/12/2026). In DBMaster vale per FIN e
' UISP ogni volta che la v2 e' accesa per la manifestazione aperta.
' (In DBMeeting la funzione omonima vale solo per la UISP: per gli agonisti FIN
' c'e' un applicativo esterno che legge ancora il vecchio formato.)
' EMERGENZA: per tornare a pubblicare vecchio e nuovo insieme basta scrivere
'     SoloPubblicazioneV2 = False
' al posto della riga qui sotto e rifare l'indice online.
Public Function SoloPubblicazioneV2() As Boolean
    SoloPubblicazioneV2 = PubblicazioneV2Attiva()
End Function

' Funzione da menu: accende o spegne la nuova pubblicazione per la
' manifestazione aperta. All'accensione chiede il nome della cartella sul
' sito, poi propone di inviare subito risorse fisse, pagina e indice.
Public Function AttivaDisattivaPubblicazioneWebV2()
    Dim idLoc As Long
    Dim attuale As String, proposta As String, scelta As String
    On Error GoTo errore

    If Not ManifestazioneAperta() Then
        MsgBox "Aprire prima la manifestazione.", vbExclamation, "Pubblicazione risultati v2"
        Exit Function
    End If
    idLoc = Forms!LocalitàDati!IdLocalità
    attuale = CartellaGara()

    If Len(attuale) > 0 Then
        If MsgBox("La nuova pubblicazione dei risultati (v2) e' ACCESA per questa manifestazione." & vbCrLf & _
                  "Cartella sul sito: /" & CARTELLA_PROGRAMMA & "/" & attuale & "/" & vbCrLf & vbCrLf & _
                  "Vuoi spegnerla? Si torna alla pubblicazione classica (pagine dei turni);" & vbCrLf & _
                  "le pagine gia' caricate restano sul sito.", _
                  vbQuestion + vbYesNo + vbDefaultButton2, "Pubblicazione risultati v2") = vbYes Then
            SalvaImpostazione idLoc, attuale, False
            ' l'indice va rifatto: ricrea la pagina con i turni e le cartelle tNN
            ' in cui la pubblicazione classica scrive i risultati
            MsgBox "Nuova pubblicazione spenta." & vbCrLf & _
                   "Rifare adesso l'indice online, per ricreare le pagine classiche dei turni.", vbInformation, "Pubblicazione risultati v2"
        End If
        Exit Function
    End If

    ' Nome della cartella: proposta luogo-data inizio, oppure quello gia'
    ' usato in passato per questa manifestazione (se era stata spenta).
    proposta = LeggiImpostazione(idLoc, "Cartella")
    If Len(proposta) > 0 Then
        ' Manifestazione gia' pubblicata in passato: si riaccende con la STESSA
        ' cartella, cosi' non si creano doppioni con nomi leggermente diversi.
        ' Il nome si chiede solo se si risponde No (per cambiarlo di proposito).
        If MsgBox("Questa manifestazione ha gia' una cartella sul sito:" & vbCrLf & _
                  "/" & CARTELLA_PROGRAMMA & "/" & proposta & "/" & vbCrLf & vbCrLf & _
                  "Riaccendere la nuova pubblicazione con questa cartella?" & vbCrLf & _
                  "(No = scegliere un nome diverso)", _
                  vbQuestion + vbYesNo, "Pubblicazione risultati v2") = vbYes Then
            scelta = proposta
        End If
    Else
        proposta = CartellaProposta(idLoc)
    End If
    If Len(scelta) = 0 Then scelta = InputBox("Nome della cartella sul sito per questa manifestazione." & vbCrLf & vbCrLf & _
                      "Indirizzo: /" & CARTELLA_PROGRAMMA & "/<nome>/" & vbCrLf & _
                      "Si puo' aggiungere l'impianto, es. livorno-bastia-12-12-2026." & vbCrLf & _
                      "Solo lettere, numeri e trattini.", "Pubblicazione risultati v2", proposta)
    scelta = PulisciNomeCartella(scelta)
    If Len(scelta) = 0 Then Exit Function                ' Annulla o nome vuoto

    SalvaImpostazione idLoc, scelta, True
    mErroreGiaSegnalato = False
    ' 27/12/2026: niente piu' domanda sull'invio. All'accensione si controlla
    ' sempre che cosa c'e' gia' sul sito in quella cartella (cambio di PC), si
    ' invia la grafica se serve e si crea l'indice online.
    mRiallinea = True
    mSitoControllato = ""
    mRecuperoRinviato = 0
    If Not MascheraImpostaAperta() Then
        MsgBox "Nuova pubblicazione accesa." & vbCrLf & _
               "Aprire la manifestazione dalla maschera di scelta e lanciare Crea indice online.", _
               vbInformation, "Pubblicazione risultati v2"
        Exit Function
    End If
    DoCmd.Hourglass True
    If GraficaDaInviare() Then InviaRisorseWebV2 True, True
    If EseguiIndiceOnline() Then
        DoCmd.Hourglass False
        MsgBox "Pubblicazione accesa e indice online inviato." & vbCrLf & vbCrLf & _
               "Indirizzo della pagina sul sito:" & vbCrLf & _
               "/" & CARTELLA_PROGRAMMA & "/" & scelta & "/" & vbCrLf & vbCrLf & _
               "Anteprima locale: " & CartellaDatiLocale() & "index.htm", _
               vbInformation, "Pubblicazione risultati v2"
    Else
        DoCmd.Hourglass False
        MsgBox "Pubblicazione accesa, ma l'indice NON e' stato inviato (vedi il registro, cartella Log)." & vbCrLf & _
               "Riprovare con Crea indice online.", vbExclamation, "Pubblicazione risultati v2"
    End If
    Exit Function
errore:
    DoCmd.Hourglass False
    SegnalaErrore "AttivaDisattivaPubblicazioneWebV2", Err.Description, True
End Function

' Cartella della manifestazione aperta se la v2 e' accesa, altrimenti "".
Private Function CartellaGara() As String
    Dim idLoc As Long
    If Not ManifestazioneAperta() Then Exit Function
    idLoc = Forms!LocalitàDati!IdLocalità
    If LeggiImpostazione(idLoc, "Attiva") = "1" Then CartellaGara = LeggiImpostazione(idLoc, "Cartella")
End Function

' Proposta: nome del luogo + data del primo turno, es. livorno-12-12-2026.
Private Function CartellaProposta(ByVal idLoc As Long) As String
    Dim primoGiorno As Variant
    On Error Resume Next
    primoGiorno = DMin("DataI", "LocalitàTurni", "IdLocalità=" & idLoc)
    CartellaProposta = NomefileLocalita()
    If IsDate(primoGiorno) Then CartellaProposta = CartellaProposta & "-" & Format$(primoGiorno, "dd\-mm\-yyyy")
End Function

' Minuscole, spazi -> trattini, solo a-z 0-9 e "-" (IIS non distingue le maiuscole).
Private Function PulisciNomeCartella(ByVal s As String) As String
    s = Replace(Trim$(s), " ", "-")
    s = SoloCaratteriId(s)
    Do While InStr(s, "--") > 0
        s = Replace(s, "--", "-")
    Loop
    Do While Left$(s, 1) = "-"
        s = mID$(s, 2)
    Loop
    Do While Right$(s, 1) = "-"
        s = Left$(s, Len(s) - 1)
    Loop
    PulisciNomeCartella = s
End Function

' True se nel front-end c'e' una tabella (locale o collegata) con questo nome.
Private Function TabellaPresente(ByVal Nome As String) As Boolean
    Dim td As Object
    For Each td In CurrentDb.TableDefs
        If StrComp(td.Name, Nome, vbTextCompare) = 0 Then TabellaPresente = True: Exit Function
    Next td
End Function

' Percorso completo del file delle impostazioni.
Private Function FileImpostazioni() As String
    FileImpostazioni = CartellaProgrammaLocale() & FILE_IMPOSTAZIONI
End Function

' Legge un valore ("Cartella" o "Attiva") della manifestazione idLoc dal file
' delle impostazioni ("" se manca). Se la manifestazione era registrata nel
' vecchio modo (senza comitato), prima la passa nel nuovo.
Private Function LeggiImpostazione(ByVal idLoc As Long, ByVal chiave As String) As String
    LeggiImpostazione = LeggiValoreIni(SezioneGara(idLoc), chiave)
    If Len(LeggiImpostazione) = 0 Then
        If AdottaVecchiaSezione(idLoc) Then LeggiImpostazione = LeggiValoreIni(SezioneGara(idLoc), chiave)
    End If
End Function

' Sezione del file per la manifestazione, es. FIN_9 oppure UISP_9. Il comitato
' serve perche' FIN e UISP hanno archivi distinti con gli stessi IdLocalità
' (27/12/2026: prima era solo Localita_9 e una gara poteva risultare accesa
' con la cartella di una gara dell'altro comitato).
Private Function SezioneGara(ByVal idLoc As Long) As String
    SezioneGara = UCase$(Trim$(Nz(Forms!inizio!Comitato, ""))) & "_" & idLoc
End Function

Private Function LeggiValoreIni(ByVal sezione As String, ByVal chiave As String) As String
    Dim buffer As String
    Dim n As Long
    buffer = String$(512, vbNullChar)
    n = IniLeggiV2(sezione, chiave, "", buffer, Len(buffer), FileImpostazioni())
    LeggiValoreIni = Trim$(Left$(buffer, n))
End Function

' Accensioni registrate prima del 27/12/2026 nella sezione [Localita_N], senza
' comitato. Si prendono solo se la cartella e' proprio di questa manifestazione:
' deve cominciare col nome della localita' e, se contiene una data, deve essere
' quella del primo turno. La vecchia sezione si cancella, cosi' non la prende
' anche l'altro comitato. Se non corrisponde si lascia dov'e' e la
' manifestazione risulta spenta: basta accenderla dal menu.
Private Function AdottaVecchiaSezione(ByVal idLoc As Long) As Boolean
    Dim vecchia As String, cartella As String, luogo As String
    Dim primoGiorno As Variant
    vecchia = "Localita_" & idLoc
    cartella = LeggiValoreIni(vecchia, "Cartella")
    If Len(cartella) = 0 Then Exit Function
    luogo = PulisciNomeCartella(NomefileLocalita())
    If Len(luogo) = 0 Then Exit Function
    If StrComp(Left$(cartella, Len(luogo)), luogo, vbTextCompare) <> 0 Then Exit Function
    If cartella Like "*##-##-####*" Then
        primoGiorno = DMin("DataI", "LocalitàTurni", "IdLocalità=" & idLoc)
        If Not IsDate(primoGiorno) Then Exit Function
        If InStr(cartella, Format$(primoGiorno, "dd\-mm\-yyyy")) = 0 Then Exit Function
    End If
    SalvaImpostazione idLoc, cartella, (LeggiValoreIni(vecchia, "Attiva") = "1")
    IniScriviV2 vecchia, vbNullString, vbNullString, FileImpostazioni()     ' chiave nulla = toglie la sezione
    AdottaVecchiaSezione = True
End Function

' Scrive cartella e interruttore della manifestazione (crea il file e la
' cartella se mancano).
Private Sub SalvaImpostazione(ByVal idLoc As Long, ByVal cartella As String, ByVal attiva As Boolean)
    Dim sezione As String
    sezione = SezioneGara(idLoc)
    CreaCartella CartellaProgrammaLocale()
    If IniScriviV2(sezione, "Cartella", cartella, FileImpostazioni()) = 0 Then
        Err.Raise vbObjectError + 513, , "Impossibile scrivere il file " & FileImpostazioni()
    End If
    IniScriviV2 sezione, "Attiva", IIf(attiva, "1", "0"), FileImpostazioni()
    IniScriviV2 sezione, "Modificata", Format$(Now, "dd\/mm\/yyyy hh\:nn\:ss"), FileImpostazioni()
End Sub


' Funzione da menu: crea l'indice online della manifestazione aperta,
' esattamente come il pulsante "Risultati online" della maschera
' ImpostaLocalitàMeeting (RisultatiOnline_Click): abilita l'invio online
' (LocalitàDati.RisultatiWeb = 1) e lancia Nuoto.CreaIndiceGare, che pubblica
' l'indice classico e, se la v2 e' accesa, anche quello nuovo.
' Usa i turni "dal/al" impostati nella maschera ImpostaLocalitàMeeting, che
' quindi deve essere aperta (anche nascosta).
Public Function CreaIndiceOnline()
    Dim inviato As Boolean
    On Error GoTo errore
    If Not ManifestazioneAperta() Or Not MascheraImpostaAperta() Then
        MsgBox "Aprire prima la manifestazione.", vbExclamation, "Indice online"
        Exit Function
    End If
    inviato = EseguiIndiceOnline()
    If PubblicazioneV2Attiva() And Not inviato Then
        MsgBox "L'indice della nuova pubblicazione (v2) NON e' stato inviato (vedi il registro, cartella Log)." & vbCrLf & _
               "Riprovare con Crea indice online.", vbExclamation, "Indice online"
    Else
        MsgBox "Indice online creato e inviato." & _
               IIf(PubblicazioneV2Attiva(), vbCrLf & "Aggiornato anche l'indice della nuova pubblicazione (v2).", ""), _
               vbInformation, "Indice online"
    End If
    Exit Function
errore:
    GestisciErrore "modPubblicazioneWeb.CreaIndiceOnline"
End Function

' Crea e invia l'indice online senza messaggi finali (menu e accensione).
' True se l'indice della nuova pubblicazione e' arrivato sul sito.
Private Function EseguiIndiceOnline() As Boolean
    mIndiceInviato = False                 ' lo accende PreparaPubblicazioneV2 se tutto va bene
    Forms!LocalitàDati!risultatiWeb = 1
    Call CreaIndiceGare
    EseguiIndiceOnline = mIndiceInviato
End Function

' La maschera ImpostaLocalitàMeeting serve a CreaIndiceGare (turni e classifiche).
Private Function MascheraImpostaAperta() As Boolean
    On Error Resume Next
    MascheraImpostaAperta = CurrentProject.AllForms("ImpostaLocalitàMeeting").IsLoaded
End Function


' =============================================================================
'  DATI LOCALI: elenco delle gare e file delle gare gia' online (27/12/2026)
' =============================================================================
' L'indice meeting.js viene riscritto per intero a ogni pubblicazione, usando
' due cose che stanno su questo PC: la tabella IndiceGare (elenco delle gare) e
' i file delle gare gia' pubblicate. Su un PC nuovo l'elenco e' vuoto (o di
' un'altra manifestazione) e i file mancano: senza questi controlli l'indice
' buono sul sito verrebbe sostituito con uno vuoto, o con tutte le gare "in
' attesa". Ogni funzione che scrive meeting.js chiama prima DatiLocaliPronti.

' True se si puo' pubblicare. Di solito costa pochissimo: una lettura
' dell'elenco e la verifica che il file meeting.js locale ci sia.
Private Function DatiLocaliPronti() As Boolean
    ' elenco vuoto o di un'altra manifestazione, oppure gare, iscritti o squadre
    ' cambiati dall'ultima volta (Nuoto.ElencoGareCambiato)
    If Not ElencoGareValido() Or ElencoGareCambiato() Then
        RiempiElencoGare                   ' Nuoto: rilegge le gare dall'archivio
        RegistraEvento "modPubblicazioneWeb.DatiLocaliPronti", "Elenco gare online ricreato dall'archivio"
    End If
    DatiLocaliPronti = RecuperaDalSito()
End Function

' True se IndiceGare contiene solo gare della manifestazione aperta. Oltre al
' numero della gara si confronta la data del turno, perche' gli archivi FIN e
' UISP possono avere gli stessi numeri.
Private Function ElencoGareValido() As Boolean
    Dim rs As Object, Tutte As Long
    Tutte = Nz(DCount("*", "IndiceGare"), 0)
    If Tutte = 0 Then Exit Function
    Set rs = CurrentDb.OpenRecordset("SELECT Count(*) AS N FROM IndiceGare AS I INNER JOIN " & _
             "([GareLocalità] AS G INNER JOIN [LocalitàTurni] AS T ON (G.[IdLocalità] = T.[IdLocalità]) AND (G.Turno = T.Turno)) " & _
             "ON I.[IdGaraLocalità] = G.[IdGaraLocalità] WHERE G.[IdLocalità] = " & Forms!LocalitàDati!IdLocalità & _
             " AND (I.DataTurno = T.DataI OR (I.DataTurno Is Null AND T.DataI Is Null))", 4)      ' 4 = sola lettura (snapshot)
    ElencoGareValido = (rs!n = Tutte)
    rs.Close
End Function

' Se su questo PC manca l'indice della manifestazione (PC nuovo), o se la
' pubblicazione e' stata appena accesa, riprende dal sito l'indice e i file
' delle gare e delle classifiche che li' risultano pubblicate. Prima si scarica
' tutto in una cartella temporanea, poi si sostituisce: se la rete cade a meta'
' i file locali restano com'erano.
' Restituisce False solo se il sito non si riesce a leggere e l'operatore
' sceglie di non pubblicare.
Private Function RecuperaDalSito() As Boolean
    Dim cartella As String, temporanea As String, motivo As String, testo As String
    Dim indice As Object, scaricati As Object, nomi As Collection
    Dim elenco() As String, voce As Variant, i As Long

    cartella = CartellaDatiLocale()
    If Not mRiallinea And Dir(cartella & "meeting.js") <> "" Then RecuperaDalSito = True: Exit Function
    If mSitoControllato = cartella Then RecuperaDalSito = True: Exit Function
    ' appena risposto No: non rifare la domanda per le altre parti dello stesso invio
    If mRecuperoRinviato > 0 Then
        If DateDiff("s", mRecuperoRinviato, Now) < 30 Then Exit Function
    End If

    On Error GoTo errore
    temporanea = Environ$("TEMP") & "\ris_v2_" & Format$(Now, "yyyymmddhhnnss") & "\"
    CreaCartella temporanea
    If Not ScaricaFTPElenco(CartellaDatiRemota(), Array("meeting.js"), temporanea, indice, motivo) Then GoTo nonLetto

    If indice.Count > 0 Then               ' 0 = sul sito non c'e' ancora: prima pubblicazione
        testo = LeggiFileTesto(temporanea & "meeting.js")
        If InStr(testo, "RIS.meeting(") = 0 Then motivo = "L'indice sul sito non e' leggibile.": GoTo nonLetto
        Set nomi = NomiPubblicati(testo)
        Set scaricati = CreateObject("Scripting.Dictionary")
        If nomi.Count > 0 Then
            ReDim elenco(0 To nomi.Count - 1)
            For Each voce In nomi
                elenco(i) = voce
                i = i + 1
            Next voce
            If Not ScaricaFTPElenco(CartellaDatiRemota(), elenco, temporanea, scaricati, motivo) Then GoTo nonLetto
        End If
        ' tutto scaricato: i file di questo PC diventano uguali a quelli del sito
        CreaCartella cartella
        TogliFileSuperati cartella, nomi
        For Each voce In scaricati.Keys
            FileCopy temporanea & voce, cartella & voce
        Next voce
        FileCopy temporanea & "meeting.js", cartella & "meeting.js"
        RegistraEvento "modPubblicazioneWeb.RecuperaDalSito", "Ripresi dal sito " & scaricati.Count & " file su " & _
                       nomi.Count & " (" & CartellaDatiRemota() & ")"
    End If
    mSitoControllato = cartella
    mRiallinea = False
    RecuperaDalSito = True

Fine:
    On Error Resume Next                   ' pulizia della cartella temporanea
    Kill temporanea & "*.*"
    RmDir Left$(temporanea, Len(temporanea) - 1)
    Exit Function

nonLetto:
    RegistraEvento "modPubblicazioneWeb.RecuperaDalSito", "Sito non letto: " & motivo
    DoCmd.Hourglass False
    If MsgBox("Non riesco a leggere dal sito quali gare sono gia' pubblicate." & vbCrLf & motivo & vbCrLf & vbCrLf & _
              "Se la manifestazione e' gia' stata pubblicata da un altro PC, continuando" & vbCrLf & _
              "le gare che mancano su questo PC tornerebbero ""in attesa"" (si rimediano ristampandole)." & vbCrLf & vbCrLf & _
              "Continuo lo stesso? (Si' se e' la prima pubblicazione)", _
              vbQuestion + vbYesNo + vbDefaultButton2, "Pubblicazione risultati v2") = vbYes Then
        mSitoControllato = cartella
        mRiallinea = False
        RecuperaDalSito = True
    Else
        mRecuperoRinviato = Now
    End If
    GoTo Fine

errore:
    motivo = Err.Description
    Resume nonLetto
End Function

' Nomi dei file da riprendere, letti dal meeting.js del sito: le gare con stato
' diverso da "attesa" (una per riga, come le scrive ScriviMeetingJs) e le
' classifiche (tutte nella riga "classifiche").
Private Function NomiPubblicati(ByVal testo As String) As Collection
    Dim nomi As New Collection, riga As Variant, parti() As String, i As Long
    Set NomiPubblicati = nomi
    For Each riga In Split(Replace(testo, vbCr, ""), vbLf)
        If InStr(riga, """classifiche"":[") > 0 Then
            parti = Split(riga, """id"":""")
            For i = 1 To UBound(parti)
                AggiungiNome nomi, "cl_", Left$(parti(i), InStr(parti(i) & """", """") - 1)
            Next i
        ElseIf InStr(riga, """stato"":") > 0 Then
            If ValoreJson(CStr(riga), "stato") <> "attesa" Then AggiungiNome nomi, "", ValoreJson(CStr(riga), "id")
        End If
    Next riga
End Function

' Accetta solo nomi semplici (lettere, cifre, "-" e "_"): il testo arriva dal
' sito e diventa il nome di un file di questo PC.
Private Sub AggiungiNome(ByVal nomi As Collection, ByVal prefisso As String, ByVal Id As String)
    Dim i As Long
    If Len(Id) = 0 Then Exit Sub
    For i = 1 To Len(Id)
        If Not (mID$(Id, i, 1) Like "[0-9A-Za-z_-]") Then Exit Sub
    Next i
    nomi.Add prefisso & Id & ".js"
End Sub

' Cancella dalla cartella locale i file dati che sul sito non risultano
' pubblicati (es. gara azzerata dall'altro PC). Un file che sul sito risulta
' pubblicato ma non si e' potuto scaricare resta quello locale. Se sul sito non
' risulta pubblicato niente non si cancella nulla: meglio un file in piu'.
Private Sub TogliFileSuperati(ByVal cartella As String, ByVal nomi As Collection)
    Dim buoni As Object, locali As New Collection, Nome As String, voce As Variant
    If nomi.Count = 0 Then Exit Sub
    Set buoni = CreateObject("Scripting.Dictionary")
    For Each voce In nomi
        buoni(LCase$(voce)) = True
    Next voce
    Nome = Dir(cartella & "*.js")
    Do While Len(Nome) > 0
        locali.Add Nome
        Nome = Dir()
    Loop
    For Each voce In locali
        If LCase$(voce) <> "meeting.js" And Not buoni.Exists(LCase$(voce)) Then Kill cartella & voce
    Next voce
End Sub


' =============================================================================
'  PREPARAZIONE (indice online): pagina guscio + meeting.js
' =============================================================================

' Chiamata da Nuoto.CreaIndiceGare dopo la pubblicazione classica (e
' all'accensione). Crea la cartella della gara, scrive la pagina index.htm
' dal modello guscio.htm (con la versione di ris.js) e meeting.js, e li
' carica sul sito.
' Restituisce True se tutto e' andato bene.
Public Function PreparaPubblicazioneV2() As Boolean
    Dim modello As String
    Dim versione As String
    Dim canale As Integer
    On Error GoTo errore

    If Len(CartellaGara()) = 0 Then Exit Function         ' v2 spenta per questa manifestazione
    If Not DatiLocaliPronti() Then Exit Function          ' elenco gare e file delle gare gia' online
    CreaCartella CartellaDatiLocale()

    ' 1. pagina index.htm: copia identica del modello (e' uguale per tutte le gare)
    modello = CartellaRisorseLocale() & FILE_MODELLO_GUSCIO
    If Dir(modello) = "" Then
        SegnalaErrore "PreparaPubblicazioneV2", "Manca il modello della pagina: " & modello & vbCrLf & _
                      "In quella cartella devono esserci guscio.htm, ris.css e ris.js.", True
        Exit Function
    End If
    ' {{VERSIONE}} = data e ora di ris.js: se ris.js cambia, l'indirizzo
    ' ris.js?v=... cambia e i browser non usano la copia vecchia in memoria.
    versione = ""
    If Dir(CartellaRisorseLocale() & "ris.js") <> "" Then versione = Format$(FileDateTime(CartellaRisorseLocale() & "ris.js"), "yyyymmddhhnnss")
    canale = FreeFile
    Open CartellaDatiLocale() & "index.htm" For Output As #canale
    Print #canale, Replace(LeggiFileTesto(modello), "{{VERSIONE}}", versione);   ' ";" = senza a capo in fondo
    Close #canale
    canale = 0

    ' 2. indice dei turni e delle gare
    If Not ScriviMeetingJs() Then Exit Function

    ' 3. invio di pagina e indice nella cartella della gara (creata se manca)
    If Not InviaFtp(CartellaDatiLocale(), Array("index.htm", "meeting.js"), CartellaDatiRemota()) Then Exit Function

    mIndiceInviato = True
    PreparaPubblicazioneV2 = True
    Exit Function
errore:
    If canale <> 0 Then Close #canale
    SegnalaErrore "PreparaPubblicazioneV2", Err.Description
End Function

' Funzione da menu (e chiamata all'accensione): carica sul sito ris.css e
' ris.js nella cartella /dbmaster/asset_risultati_v2/, comune a tutte le
' manifestazioni. Dal menu si usa solo quando si aggiornano quei due file.
' Insieme parte versione.txt, con la data del piu' recente dei due: serve a
' GraficaDaInviare per non sostituire una grafica piu' nuova.
'   soloGrafica = True: non rimanda la pagina della manifestazione (lo fa
'   subito dopo la creazione dell'indice).
Public Function InviaRisorseWebV2(Optional ByVal silenzioso As Boolean = False, _
                                  Optional ByVal soloGrafica As Boolean = False) As Boolean
    Dim cartella As String, canale As Integer
    On Error GoTo errore

    cartella = CartellaRisorseLocale()
    If Dir(cartella & "ris.css") = "" Or Dir(cartella & "ris.js") = "" Then
        SegnalaErrore "InviaRisorseWebV2", "Mancano ris.css o ris.js in " & cartella, True
        Exit Function
    End If
    canale = FreeFile
    Open cartella & "versione.txt" For Output As #canale
    Print #canale, VersioneGrafica()
    Close #canale
    canale = 0
    If Not InviaFtp(cartella, Array("ris.css", "ris.js", "versione.txt"), CARTELLA_PROGRAMMA & "/" & CARTELLA_RISORSE) Then Exit Function
    ' pagina della manifestazione aperta con la nuova versione di ris.js
    If Not soloGrafica And Len(CartellaGara()) > 0 Then PreparaPubblicazioneV2
    If Not silenzioso Then MsgBox "Risorse inviate (ris.css, ris.js).", vbInformation, "Pubblicazione risultati v2"
    InviaRisorseWebV2 = True
    Exit Function
errore:
    If canale <> 0 Then Close #canale
    SegnalaErrore "InviaRisorseWebV2", Err.Description, True
End Function

' Data e ora del piu' recente fra ris.css e ris.js di questo PC, es. 20261221093000.
Private Function VersioneGrafica() As String
    Dim d As Date
    d = FileDateTime(CartellaRisorseLocale() & "ris.js")
    If FileDateTime(CartellaRisorseLocale() & "ris.css") > d Then d = FileDateTime(CartellaRisorseLocale() & "ris.css")
    VersioneGrafica = Format$(d, "yyyymmddhhnnss")
End Function

' All'accensione: True se la grafica del sito manca o e' piu' vecchia di quella
' di questo PC. Cosi' un PC non aggiornato non rimette online la grafica
' vecchia. Se il sito non si legge, nel dubbio si invia.
Private Function GraficaDaInviare() As Boolean
    Dim scaricati As Object, versioneSito As String, temporanea As String
    GraficaDaInviare = True
    On Error GoTo Fine
    temporanea = Environ$("TEMP") & "\ris_v2_grafica\"
    CreaCartella temporanea
    If Dir(temporanea & "versione.txt") <> "" Then Kill temporanea & "versione.txt"
    If ScaricaFTPElenco(CARTELLA_PROGRAMMA & "/" & CARTELLA_RISORSE, Array("versione.txt"), temporanea, scaricati) Then
        If scaricati.Count > 0 Then
            versioneSito = Trim$(PrimaRigaFile(temporanea & "versione.txt"))
            If versioneSito Like "##############" Then GraficaDaInviare = (VersioneGrafica() > versioneSito)
        End If
    End If
Fine:
End Function

' Funzione da menu (stessa voce di prima): AZZERA i risultati pubblicati,
' nella v2 se e' accesa, altrimenti nella pubblicazione CLASSICA, per tutta la
' manifestazione oppure per una sola gara.
'   - Si scrive turno-gara (es. 2-15 = gara 15 del turno 2) oppure TUTTE.
'   - Classica: cancella i file della gara (o di tutte le gare) nelle
'     cartelle AppoggioFile\web\<localita'>\tNN\ (restano 00_indice.txt e
'     1000_fine_corpo.txt), ricompone le pagine <localita'>_tNN.htm e le
'     ricarica sul sito: la gara sparisce dalla pagina del turno.
'   - v2: cancella i file .js della gara (o tutti) e ripubblica index.htm
'     e meeting.js: la gara torna "da disputare".
' Serve dopo le prove, o quando nella cartella classica sono rimasti
' risultati di una manifestazione precedente nello stesso luogo.
' Sul sito i vecchi file non si cancellano: semplicemente non sono piu'
' collegati (alla prossima stampa della gara vengono sovrascritti).
Public Function AzzeraPubblicazioneWebV2()
    Dim scelta As String
    Dim parti() As String
    Dim numTurno As Integer, numGara As Integer
    Dim Descrizione As String
    Dim nClassica As Long, nV2 As Long
    Dim esitoClassica As String, esitoV2 As String
    On Error GoTo errore

    If Not ManifestazioneAperta() Then
        MsgBox "Aprire prima la manifestazione.", vbExclamation, "Azzera pubblicazione online"
        Exit Function
    End If

    ' su un PC nuovo prima si recuperano i file dal sito, altrimenti la gara
    ' azzerata tornerebbe online insieme alle altre (27/12/2026)
    If PubblicazioneV2Attiva() Then
        If Not DatiLocaliPronti() Then Exit Function
    End If

    scelta = InputBox("Quali risultati online vuoi azzerare?" & vbCrLf & vbCrLf & _
                      "Una gara: scrivi turno-gara, es. 2-15 (gara 15 del turno 2)" & vbCrLf & _
                      "Tutta la manifestazione: scrivi TUTTE" & vbCrLf & vbCrLf & _
                      "Vale per la " & IIf(SoloPubblicazioneV2(), "nuova pubblicazione (v2).", "pubblicazione classica."), _
                      "Azzera pubblicazione online")
    scelta = UCase$(Trim$(scelta))
    If Len(scelta) = 0 Then Exit Function                ' Annulla

    If Left$(scelta, 4) = "TUTT" Then
        If MsgBox("Cancello TUTTI i risultati online della manifestazione" & vbCrLf & _
                  "(" & IIf(SoloPubblicazioneV2(), "nuova pubblicazione v2", "pubblicazione classica") & ")?" & vbCrLf & vbCrLf & _
                  "Le pagine sul sito torneranno senza risultati.", _
                  vbQuestion + vbYesNo + vbDefaultButton2, "Azzera pubblicazione online") <> vbYes Then Exit Function
        numTurno = 0: numGara = 0
        Descrizione = "tutta la manifestazione"
    Else
        parti = Split(Replace(Replace(scelta, " ", ""), "/", "-"), "-")
        If UBound(parti) <> 1 Then GoTo formatoErrato
        If Not (IsNumeric(parti(0)) And IsNumeric(parti(1))) Then GoTo formatoErrato
        numTurno = CInt(parti(0)): numGara = CInt(parti(1))
        If numTurno <= 0 Or numGara <= 0 Then GoTo formatoErrato
        Descrizione = DescrizioneGaraIndice(numTurno, numGara)
        If Len(Descrizione) = 0 Then
            MsgBox "Nell'indice gare non c'e' la gara " & numGara & " del turno " & numTurno & "." & vbCrLf & _
                   "(se l'indice non e' aggiornato, eseguire prima Crea indice online)", _
                   vbExclamation, "Azzera pubblicazione online"
            Exit Function
        End If
        If MsgBox("Cancello i risultati online di:" & vbCrLf & vbCrLf & Descrizione & vbCrLf & vbCrLf & _
                  "(" & IIf(SoloPubblicazioneV2(), "nuova pubblicazione v2", "pubblicazione classica") & ")?", _
                  vbQuestion + vbYesNo + vbDefaultButton2, "Azzera pubblicazione online") <> vbYes Then Exit Function
    End If

    DoCmd.Hourglass True
    mErroreGiaSegnalato = False
    ' rev. 27/12/2026: con la sola v2 le pagine classiche dei turni non si
    ' toccano (AzzeraClassica le ricaricherebbe sul sito)
    If Not SoloPubblicazioneV2() Then
        nClassica = AzzeraClassica(numTurno, numGara)
        esitoClassica = vbCrLf & "Pubblicazione classica: " & nClassica & " file cancellati, pagine dei turni ricaricate."
    End If
    If PubblicazioneV2Attiva() Then
        nV2 = AzzeraFileV2(numTurno, numGara)
        If PreparaPubblicazioneV2() Then
            esitoV2 = vbCrLf & "Nuova pubblicazione (v2): " & nV2 & " file cancellati, indice ripubblicato."
        Else
            esitoV2 = vbCrLf & "Nuova pubblicazione (v2): " & nV2 & " file cancellati, ma l'invio dell'indice NON e' riuscito (vedi registro)."
        End If
    End If
    DoCmd.Hourglass False

    MsgBox "Azzerati i risultati online di " & Descrizione & "." & vbCrLf & esitoClassica & esitoV2, _
           vbInformation, "Azzera pubblicazione online"
    Exit Function

formatoErrato:
    MsgBox "Scrivere turno-gara (es. 2-15) oppure TUTTE.", vbExclamation, "Azzera pubblicazione online"
    Exit Function
errore:
    DoCmd.Hourglass False
    SegnalaErrore "AzzeraPubblicazioneWebV2", Err.Description, True
End Function

' Descrizione della gara dall'indice gare (es. "Turno 2 - gara 15: 100SL F M"),
' "" se la gara non c'e'. In DBMaster una gara mista ha una riga per sesso:
' si elencano tutti (l'azzeramento vale per tutti i sessi della gara).
Private Function DescrizioneGaraIndice(ByVal numTurno As Integer, ByVal numGara As Integer) As String
    Dim rs As Object, sessi As String, Gara As String
    Set rs = CurrentDb.OpenRecordset("SELECT Gara, Sesso FROM IndiceGare WHERE Turno=" & numTurno & _
                                     " AND GaraNum=" & numGara & " ORDER BY Sesso", dbOpenSnapshot)
    Do Until rs.EOF
        Gara = Nz(rs!Gara, "")
        sessi = sessi & " " & Nz(rs!Sesso, "")
        rs.MoveNext
    Loop
    rs.Close
    If Len(Gara) > 0 Then DescrizioneGaraIndice = "Turno " & numTurno & " - gara " & numGara & ": " & Gara & sessi
End Function

' Pubblicazione CLASSICA: cancella i file di risultati della gara (turno,
' gara) o di tutte le gare (turno = 0) nelle cartelle tNN della localita',
' poi ricompone le pagine dei turni toccati e le ricarica sul sito.
' I nomi dei file vengono da QryEsportaRisultatiWeb.NomeFileWeb:
'   TT-GG-IdGara-Sesso.txt   (TT turno, GG gara)
' Non si toccano 00_indice.txt e 1000_fine_corpo.txt (testa e coda della
' pagina del turno, scritte da Nuoto.IndiceGareHtml). Restituisce quanti file ha cancellato.
Private Function AzzeraClassica(ByVal numTurno As Integer, ByVal numGara As Integer) As Long
    Dim cartellaWebLoc As String, cartellaTurno As String
    Dim Nome As String, schema As String
    Dim turni As New Collection, daCancellare As New Collection
    Dim pagine() As String
    Dim t As Variant, f As Variant
    Dim n As Long, i As Long

    cartellaWebLoc = PercorsoDatabase & "AppoggioFile\web\" & NomefileLocalita() & "\"
    If Dir(cartellaWebLoc, vbDirectory) = "" Then Exit Function

    ' cartelle dei turni da trattare (tNN)
    If numTurno > 0 Then
        If Dir(cartellaWebLoc & "t" & Format$(numTurno, "00"), vbDirectory) <> "" Then turni.Add "t" & Format$(numTurno, "00")
    Else
        Nome = Dir(cartellaWebLoc & "t*", vbDirectory)
        Do While Len(Nome) > 0
            If (GetAttr(cartellaWebLoc & Nome) And vbDirectory) = vbDirectory Then
                If Len(Nome) = 3 And IsNumeric(mID$(Nome, 2)) Then turni.Add Nome
            End If
            Nome = Dir()
        Loop
    End If
    If turni.Count = 0 Then Exit Function

    ' file da cancellare (prima l'elenco, poi si cancella)
    For Each t In turni
        cartellaTurno = cartellaWebLoc & t & "\"
        If numTurno > 0 Then
            schema = Format$(numTurno, "00") & "-" & Format$(numGara, "00") & "-*.txt"
        Else
            schema = "*.txt"
        End If
        Nome = Dir(cartellaTurno & schema)
        Do While Len(Nome) > 0
            If StrComp(Nome, "00_indice.txt", vbTextCompare) <> 0 And _
               StrComp(Nome, "1000_fine_corpo.txt", vbTextCompare) <> 0 Then
                daCancellare.Add cartellaTurno & Nome
            End If
            Nome = Dir()
        Loop
    Next t
    For Each f In daCancellare
        SetAttr f, vbNormal
        Kill f
        n = n + 1
    Next f

    ' ricompone e ricarica le pagine dei turni (anche se non c'era nulla:
    ' sul sito potevano esserci risultati vecchi)
    ReDim pagine(0 To turni.Count - 1)
    i = 0
    For Each t In turni
        pagine(i) = NomefileLocalita() & "_" & t & ".htm"
        Call UnisciFileweb(pagine(i), cartellaWebLoc & t & "\", cartellaWebLoc)
        i = i + 1
    Next t
    If Not UploadFTPElenco(cartellaWebLoc, pagine, "", True) Then
        SegnalaErrore "AzzeraClassica", "Invio delle pagine dei turni non riuscito (" & cartellaWebLoc & ")", True
    End If
    AzzeraClassica = n
End Function

' Pubblicazione v2: cancella i file dati della gara (tTT-gGG-*.js) o tutti
' i file .js della manifestazione (turno = 0; meeting.js viene riscritto
' subito dopo da PreparaPubblicazioneV2). Restituisce quanti file ha cancellato.
Private Function AzzeraFileV2(ByVal numTurno As Integer, ByVal numGara As Integer) As Long
    Dim cartella As String, Nome As String, schema As String
    Dim elenco As New Collection
    Dim voce As Variant
    cartella = CartellaDatiLocale()
    If Dir(cartella, vbDirectory) = "" Then Exit Function
    If numTurno > 0 Then
        schema = "t" & Format$(numTurno, "00") & "-g" & Format$(numGara, "00") & "-*.js"
    Else
        schema = "*.js"
    End If
    Nome = Dir(cartella & schema)
    Do While Len(Nome) > 0
        elenco.Add Nome
        Nome = Dir()
    Loop
    For Each voce In elenco
        ' meeting.js non si cancella: viene riscritto subito dopo, e se mancasse
        ' il programma riprenderebbe dal sito i risultati appena azzerati
        If LCase$(voce) <> "meeting.js" Then
            Kill cartella & voce
            AzzeraFileV2 = AzzeraFileV2 + 1
        End If
    Next voce
End Function


' =============================================================================
'  RISULTATI DI GARA (a ogni stampa)
' =============================================================================

' Chiamata da Nuoto.trasferisciRisultatiWeb dopo la pubblicazione classica.
' Legge la stessa query della pubblicazione classica (QryEsportaRisultatiWeb,
' che contiene le gare appena stampate, tabella StampaRisultati), scrive un
' file dati per ogni gara e sesso (una riga di IndiceGare), riscrive
' meeting.js e carica tutto con un solo collegamento FTP.
'   Passaggi = 1 se nella stampa sono richiesti i passaggi (come la classica).
Public Function PubblicaGareV2(Optional ByVal Passaggi As Integer = 0) As Boolean
    Dim qdf As Object, prm As Object, rs As Object
    Dim cartella As String
    Dim idLink As String, idLinkCorrente As String
    Dim IdGara As String
    Dim riga As String
    Dim Staffetta As Boolean
    Dim Batterie As Object                 ' Scripting.Dictionary CodiceAtleta -> Array(batteria, corsia)
    Dim valori As Variant
    Dim conPassaggi As Boolean
    ' Gare lette, per IdLink. Si usano dizionari invece di "gara corrente"
    ' perche' le righe di una stessa gara potrebbero non essere consecutive.
    Dim gRighe As Object, gNum As Object, gTitolo As Object, gStaff As Object, gBatt As Object
    Dim chiave As Variant
    Dim nomi() As String, i As Long
    Dim fase As String                     ' per il registro: dove si e' fermato
    On Error GoTo errore

    If Len(CartellaGara()) = 0 Then Exit Function         ' v2 spenta per questa manifestazione
    If Not DatiLocaliPronti() Then Exit Function          ' elenco gare e file delle gare gia' online
    fase = "preparazione"
    cartella = CartellaDatiLocale()
    CreaCartella cartella
    Set gRighe = CreateObject("Scripting.Dictionary")
    Set gNum = CreateObject("Scripting.Dictionary")
    Set gTitolo = CreateObject("Scripting.Dictionary")
    Set gStaff = CreateObject("Scripting.Dictionary")
    Set gBatt = CreateObject("Scripting.Dictionary")

    ' Stessa query della pubblicazione classica. I parametri (riferimenti a
    ' maschere aperte: [Forms]![Inizio]![Comitato] e
    ' [Forms]![ImpostaLocalitàMeeting]![CercaLocalità]) si risolvono con Eval,
    ' come fa Access quando la query si apre da sola.
    fase = "apertura QryEsportaRisultatiWeb"
    Set qdf = CurrentDb.QueryDefs("QryEsportaRisultatiWeb")
    For Each prm In qdf.Parameters
        prm.Value = Eval(prm.Name)
    Next prm
    Set rs = qdf.OpenRecordset(dbOpenSnapshot)

    idLinkCorrente = vbNullChar
    Do Until rs.EOF
        idLink = EstraiIdLink(Nz(rs!IdLinkHtml, ""))

        ' ---- cambio di gara: preparo i dati che valgono per tutta la gara
        If idLink <> idLinkCorrente Then
            idLinkCorrente = idLink
            fase = "lettura gara " & idLink
            Staffetta = (Nz(rs!Staffetta, 0) <> 0)
            IdGara = Nz(rs!IdGara, "")
            If Not gRighe.Exists(idLink) Then
                gRighe.Add idLink, ""
                gNum.Add idLink, 0
                gTitolo.Add idLink, TitoloStampa(Nz(rs!Descgara, ""), Nz(rs!GaraTurno, ""))
                gStaff.Add idLink, Staffetta
                gBatt.Add idLink, CreateObject("Scripting.Dictionary")   ' batterie distinte, per il conteggio
            End If
            ' batteria e corsia: solo gare individuali (per le staffette la
            ' chiave verso la squadra non e' nei dati di stampa)
            If Staffetta Then
                Set Batterie = CreateObject("Scripting.Dictionary")
            Else
                Set Batterie = LeggiBatterie(rs!IdGaraLocalità)
            End If
            ' passaggi: come la classica, solo se richiesti; non per l'australiana.
            ' Dal 27/12/2026 anche per le staffette (come DBMeeting): si leggono
            ' con la Registrazione della squadra, vedi PassaggiJson. La pagina
            ' web li raggruppa per frazione.
            conPassaggi = (Passaggi = 1) And (UCase$(Left$(IdGara, 3)) <> "AUS")
        End If

        ' ---- una riga di risultato
        riga = "{" & CoppiaJson("pos", PulisciPiazzamento(Nz(rs!PiazzamentoTxt, "")))
        If Staffetta Then
            ' staffetta: nome della societa' (il campo Società della query
            ' contiene anche la categoria, che qui sta gia' nel gruppo)
            riga = riga & "," & CoppiaJson("atleta", Nz(rs!Atleta, ""))
            riga = riga & "," & CoppiaJson("soc", Nz(rs!Atleta, ""))
        Else
            riga = riga & "," & CoppiaJson("atleta", Nz(rs!AtletatXT, ""))
            riga = riga & "," & CoppiaJson("anno", Nz(rs!AnnoNascita, ""))
            riga = riga & "," & CoppiaJson("soc", Nz(rs!Società, ""))
        End If
        riga = riga & "," & CoppiaJson("tempo", Trim$(Nz(rs!TempoGaraTxt, "")))
        riga = riga & "," & CoppiaJson("punti", Trim$(Nz(rs!PunteggioTxt, "")))
        ' primato (es. "RI (M25)"): come la classica, sempre se presente
        If Len(Trim$(Nz(rs!DescPrimatoTxt, ""))) > 0 Then riga = riga & "," & CoppiaJson("rec", "R." & Replace(rs!DescPrimatoTxt, " ", ""))
        ' categoria master (M25, M30... o fascia della staffetta): nella pagina
        ' diventa il gruppo "Categoria ..." della scheda "Per categoria".
        ' Vuota per l'australiana (la query la lascia vuota apposta).
        If Len(Trim$(Nz(rs!DescCategoria, ""))) > 0 Then riga = riga & "," & CoppiaJson("cat", Trim$(rs!DescCategoria))
        If Staffetta Then
            If Len(Nz(rs!DescRido, "")) > 0 Then riga = riga & "," & CoppiaJson("fraz", rs!DescRido)
            ' tutti i passaggi della squadra, stesso formato delle individuali
            If conPassaggi Then riga = riga & PassaggiJson(rs!IdGaraLocalità, "", Nz(rs!Registrazione, 0))
        Else
            If Batterie.Exists(CStr(Nz(rs!CodiceAtleta, ""))) Then
                valori = Batterie(CStr(rs!CodiceAtleta))
                riga = riga & ",""batt"":" & CLng(valori(0)) & ",""corsia"":" & CLng(valori(1))
                If Not gBatt(idLink).Exists(CStr(valori(0))) Then gBatt(idLink).Add CStr(valori(0)), True
            End If
            If conPassaggi Then riga = riga & PassaggiJson(rs!IdGaraLocalità, Nz(rs!CodiceAtleta, ""))
        End If
        riga = riga & "}"

        gRighe(idLink) = gRighe(idLink) & IIf(gNum(idLink) > 0, "," & vbCrLf, "") & riga
        gNum(idLink) = gNum(idLink) + 1
        rs.MoveNext
    Loop
    rs.Close
    Set rs = Nothing

    ' un file per gara
    For Each chiave In gRighe.Keys
        fase = "scrittura gara " & chiave
        ScriviFileGara cartella, IdGaraV2(CStr(chiave)), gTitolo(chiave), gStaff(chiave), gNum(chiave), gBatt(chiave).Count, gRighe(chiave)
    Next chiave

    ' indice aggiornato e invio di tutto in un colpo solo
    fase = "meeting.js"
    If Not ScriviMeetingJs() Then Exit Function
    ReDim nomi(0 To gRighe.Count)
    i = 0
    For Each chiave In gRighe.Keys
        nomi(i) = IdGaraV2(CStr(chiave)) & ".js"
        i = i + 1
    Next chiave
    nomi(i) = "meeting.js"
    fase = "invio FTP"
    If Not InviaFtp(cartella, nomi, CartellaDatiRemota()) Then Exit Function

    PubblicaGareV2 = True
    Exit Function
errore:
    SegnalaErrore "PubblicaGareV2", "(" & fase & ") " & Err.Description
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close
End Function

' Scrive il file dati di una gara. La PRIMA riga contiene i dati riassuntivi
' (titolo, numero atleti, batterie, ora) che ScriviMeetingJs rilegge per
' costruire l'indice senza riaprire le query: non spostarli su piu' righe.
' Stato: "ufficiale" (stampa risultati) o "provvisorio" (batterie online).
Private Sub ScriviFileGara(ByVal cartella As String, ByVal Id As String, ByVal Titolo As String, _
                           ByVal Staffetta As Boolean, ByVal atleti As Long, ByVal numBatterie As Long, _
                           ByVal righe As String, Optional ByVal Stato As String = "ufficiale")
    Dim canale As Integer
    canale = FreeFile
    Open cartella & Id & ".js" For Output As #canale
    Print #canale, "RIS.gara({" & CoppiaJson("id", Id) & "," & CoppiaJson("titolo", Titolo) & _
                   ",""atleti"":" & atleti & ",""batterie"":" & numBatterie & _
                   ",""staffetta"":" & IIf(Staffetta, "true", "false") & _
                   "," & CoppiaJson("aggiornato", OraJson()) & "," & CoppiaJson("stato", Stato) & ","
    Print #canale, """righe"":["
    Print #canale, righe
    Print #canale, "]});"
    Close #canale
End Sub

' Batteria e corsia degli iscritti di una gara (MeetingIscrizioni).
' Restituisce un dizionario CodiceAtleta -> Array(batteria, corsia).
' La batteria e' quella del cronometraggio (campo SerieCrono, come in
' DBMeeting). Corsia 98/99 = non assegnata -> 0.
' In caso di problemi restituisce un dizionario vuoto: la gara si pubblica
' lo stesso, solo senza la scheda Batterie.
Private Function LeggiBatterie(ByVal IdGaraLocalita As Long) As Object
    Dim d As Object, rs As Object
    Dim Corsia As Long, Batteria As Long
    Set d = CreateObject("Scripting.Dictionary")
    Set LeggiBatterie = d
    On Error GoTo Fine

    Set rs = CurrentDb.OpenRecordset("SELECT CodiceAtleta, SerieCrono, Corsia FROM MeetingIscrizioni " & _
                                     "WHERE IdGaraLocalità=" & IdGaraLocalita, dbOpenSnapshot)
    Do Until rs.EOF
        Batteria = Nz(rs!SerieCrono, 0)
        Corsia = Nz(rs!Corsia, 0)
        If Corsia >= 98 Then Corsia = 0
        If Batteria > 0 And Not d.Exists(CStr(Nz(rs!CodiceAtleta, ""))) Then
            d.Add CStr(rs!CodiceAtleta), Array(Batteria, Corsia)
        End If
        rs.MoveNext
    Loop
Fine:
    If Err.Number <> 0 Then RegistraEvento "modPubblicazioneWeb.LeggiBatterie", "Gara " & IdGaraLocalita & ": " & Err.Description
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close
End Function

' Passaggi di un atleta come  ,"pass":[["50","00.27.92","27,92"],...]
' (vuoto se non ce ne sono).
'   Gare individuali: stessa query della classica (qryPassaggio, che in
'     DBMaster ha solo i parametri gara e atleta).
'   Staffette: passare registrazioneSquadra (Staffette.Registrazione). Si legge
'     la tabella Passaggi per gara e registrazione, come fa la stampa (il
'     sottoreport Passaggi di ReportRisultati). Con qryPassaggio due squadre
'     della stessa societa' nella stessa gara avrebbero i passaggi mescolati.
Private Function PassaggiJson(ByVal IdGaraLocalita As Long, ByVal CodiceAtleta As String, _
                              Optional ByVal registrazioneSquadra As Long = 0) As String
    Dim db As Object, qdf As Object, rs As Object, testo As String
    On Error GoTo Fine
    Set db = CurrentDb                     ' tenuto in una variabile (errore DAO 3420)
    If registrazioneSquadra <> 0 Then
        Set rs = db.OpenRecordset("SELECT Distanza, Tempo, Parziale FROM Passaggi " & _
                                  "WHERE IdGaraLocalità = " & IdGaraLocalita & _
                                  " AND Registrazione = " & registrazioneSquadra & _
                                  " ORDER BY Distanza", dbOpenSnapshot)
    Else
        Set qdf = db.QueryDefs("qryPassaggio")
        qdf.Parameters("[IdGaraLocalitàImp]").Value = IdGaraLocalita
        qdf.Parameters("[CodiceAtletaImp]").Value = CodiceAtleta
        Set rs = qdf.OpenRecordset(dbOpenSnapshot)
    End If
    Do Until rs.EOF
        testo = testo & IIf(Len(testo) > 0, ",", "") & "[" & TestoJson(Nz(rs!Distanza, "")) & "," & _
                TestoJson(Nz(rs!Tempo, "")) & "," & TestoJson(Nz(rs!Parziale, "")) & "]"
        rs.MoveNext
    Loop
    If Len(testo) > 0 Then PassaggiJson = ",""pass"":[" & testo & "]"
Fine:
    If Err.Number <> 0 Then RegistraEvento "modPubblicazioneWeb.PassaggiJson", "Gara " & IdGaraLocalita & " atleta " & CodiceAtleta & " registrazione " & registrazioneSquadra & ": " & Err.Description
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close
End Function

' Titolo della gara dalla stampa: DescGara senza la parte "Gara n / Turno n"
' (che la pagina mostra gia' a parte):
'   "50 Stile Libero Femmine Gara 3 / Turno 1" -> "50 Stile Libero Femmine"
Private Function TitoloStampa(ByVal Descgara As String, ByVal GaraTurno As String) As String
    Dim t As String
    t = Descgara
    If Len(GaraTurno) > 0 Then t = Replace(t, GaraTurno, "")
    t = Trim$(t)
    Do While Right$(t, 1) = "-"
        t = Trim$(Left$(t, Len(t) - 1))
    Loop
    TitoloStampa = t
End Function

' Piazzamento come lo vuole la pagina: solo il numero, il resto com'e'.
'   "1" , "1)" , "1." -> "1"
'   "3(1)" -> "3"   (tra parentesi c'e' il piazzamento regionale: nella
'                     classifica ufficiale conta il primo numero)
'   "nc", "sq", "fc", "SQ", "FG" -> invariati (fuori classifica)
Private Function PulisciPiazzamento(ByVal p As String) As String
    Dim i As Long
    p = Trim$(p)
    i = 0
    Do While i < Len(p)
        If Not (mID$(p, i + 1, 1) Like "#") Then Exit Do
        i = i + 1
    Loop
    If i > 0 Then p = Left$(p, i)
    PulisciPiazzamento = p
End Function


' =============================================================================
'  INDICE DELLA MANIFESTAZIONE (meeting.js)
' =============================================================================

' Riscrive meeting.js dalla tabella IndiceGare (riempita da CreaIndiceGare:
' in DBMaster una riga per gara e sesso, Categoria vuota).
' Una gara e' "pubblicata" se il suo file dati esiste nella cartella locale:
' in quel caso titolo, atleti e batterie si rileggono dalla prima riga del file.
Private Function ScriviMeetingJs() As Boolean
    Dim rs As Object
    Dim cartella As String
    Dim testo As String, turni As String, Gare As String
    Dim TurnoCorrente As Long
    Dim Id As String, Intestazione As String, Titolo As String
    Dim primo As Boolean
    Dim canale As Integer
    Dim Stato As String                    ' "ufficiale" o "provvisorio" (dal file della gara)
    Dim orariGare As Object                ' IdGaraLocalità -> orario previsto (previsione tempi)
    Dim titoloMan As String, luogoMan As String
    On Error GoTo errore

    cartella = CartellaDatiLocale()
    Set orariGare = OrariPrevistiGare()
    Set rs = CurrentDb.OpenRecordset("SELECT * FROM IndiceGare ORDER BY Turno, GaraNum, Sesso, OrdineCategorie", dbOpenSnapshot)
    TurnoCorrente = -1
    primo = True
    Do Until rs.EOF
        If rs!Turno <> TurnoCorrente Then
            If TurnoCorrente >= 0 Then turni = turni & Gare & vbCrLf & "]}"
            turni = turni & IIf(primo, "", "," & vbCrLf) & "{""n"":" & rs!Turno & "," & _
                    CoppiaJson("data", DataJson(rs!DataTurno)) & "," & _
                    CoppiaJson("periodo", PeriodoTxt(Nz(rs!Periodo, ""))) & "," & _
                    CoppiaJson("titolo", Nz(rs!DescTurno, "")) & OrariTurnoJson(rs!Turno) & ",""gare"":["
            Gare = ""
            TurnoCorrente = rs!Turno
            primo = False
        End If

        Id = IdGaraV2(Nz(rs!idLink, ""))
        Gare = Gare & IIf(Len(Gare) > 0, ",", "") & vbCrLf & "{" & CoppiaJson("id", Id) & _
               ",""gara"":" & Nz(rs!GaraNum, 0) & "," & CoppiaJson("sesso", Nz(rs!Sesso, "")) & "," & _
               CoppiaJson("specialita", Nz(rs!Gara, "")) & "," & _
               CoppiaJson("breve", BreveGara(Nz(rs!Gara, ""), Nz(rs!Sesso, ""), Nz(rs!Categoria, "")))
        If orariGare.Exists(CStr(Nz(rs!IdGaraLocalità, 0))) Then
            Gare = Gare & "," & CoppiaJson("orario", orariGare(CStr(rs!IdGaraLocalità)))
        End If
        If Dir(cartella & Id & ".js") <> "" Then
            ' pubblicata: riassunto dalla prima riga del file dati
            Intestazione = PrimaRigaFile(cartella & Id & ".js")
            Titolo = ValoreJson(Intestazione, "titolo")
            If Len(Titolo) = 0 Then Titolo = Titologara(Nz(rs!Gara, ""), Nz(rs!Sesso, ""), Nz(rs!Categoria, ""))
            ' stato letto dal file (27/12/2026): "provvisorio" per le gare con
            ' solo batterie pubblicate; i file senza stato contano come ufficiali
            Stato = ValoreJson(Intestazione, "stato")
            If Stato <> "provvisorio" Then Stato = "ufficiale"
            Gare = Gare & "," & CoppiaJson("titolo", Titolo) & "," & CoppiaJson("stato", Stato) & _
                   "," & CoppiaJson("aggiornato", ValoreJson(Intestazione, "aggiornato")) & _
                   ",""atleti"":" & Val(ValoreJson(Intestazione, "atleti")) & _
                   ",""batterie"":" & Val(ValoreJson(Intestazione, "batterie")) & _
                   ",""staffetta"":" & IIf(ValoreJson(Intestazione, "staffetta") = "true", "true", "false") & "}"
        Else
            Gare = Gare & "," & CoppiaJson("titolo", Titologara(Nz(rs!Gara, ""), Nz(rs!Sesso, ""), Nz(rs!Categoria, ""))) & _
                   "," & CoppiaJson("stato", "attesa") & "}"
        End If
        rs.MoveNext
    Loop
    If TurnoCorrente >= 0 Then turni = turni & Gare & vbCrLf & "]}"
    rs.Close
    Set rs = Nothing

    ' Titolo e luogo: in DBMaster c'e' solo Località.Descrizione, su piu'
    ' righe (la classica la divide allo stesso modo): prima riga = titolo,
    ' le altre = sottotitolo.
    DescrizioneManifestazione titoloMan, luogoMan
    testo = "RIS.meeting({" & CoppiaJson("codice", CartellaGara()) & "," & vbCrLf & _
            CoppiaJson("titolo", titoloMan) & "," & vbCrLf & _
            CoppiaJson("luogo", luogoMan) & "," & vbCrLf & _
            CoppiaJson("date", "") & "," & vbCrLf & _
            CoppiaJson("aggiornato", OraJson()) & "," & vbCrLf & _
            """turni"":[" & vbCrLf & turni & vbCrLf & "]," & vbCrLf & _
            """documenti"":[" & DocumentiJson() & "]," & vbCrLf & _
            """classifiche"":[" & ClassificheJson(cartella) & "]" & vbCrLf & "});"

    canale = FreeFile
    Open cartella & "meeting.js" For Output As #canale
    Print #canale, testo
    Close #canale
    ScriviMeetingJs = True
    Exit Function
errore:
    SegnalaErrore "ScriviMeetingJs", Err.Description
    On Error Resume Next
    If canale <> 0 Then Close #canale
    If Not rs Is Nothing Then rs.Close
End Function

' Titolo (prima riga) e sottotitolo (righe successive, separate da " - ")
' della manifestazione aperta, da Località.Descrizione.
Private Sub DescrizioneManifestazione(ByRef Titolo As String, ByRef sottotitolo As String)
    Dim d As String, righe() As String, i As Long
    On Error Resume Next
    Titolo = "": sottotitolo = ""
    d = Nz(DLookup("Descrizione", "Località", "IdLocalità=" & Forms!LocalitàDati!IdLocalità), "")
    d = Replace(d, vbCrLf, vbLf)
    d = Replace(d, vbCr, vbLf)
    righe = Split(d, vbLf)
    For i = LBound(righe) To UBound(righe)
        If Len(Trim$(righe(i))) > 0 Then
            If Len(Titolo) = 0 Then
                Titolo = Trim$(righe(i))
            Else
                sottotitolo = sottotitolo & IIf(Len(sottotitolo) > 0, " - ", "") & Trim$(righe(i))
            End If
        End If
    Next i
End Sub

' Orari del turno per l'indice:  ,"apertura":"14:00","inizio":"15:00","fine":"18:40"
' Apertura vasca e inizio gare da LocalitàTurni; la fine prevista e' l'ultima
' FinePrevista della previsione tempi (tabella PTSequenza), se e' stata
' calcolata. Ogni dato mancante viene semplicemente omesso.
Private Function OrariTurnoJson(ByVal Turno As Long) As String
    Dim idLoc As Long, criterio As String, testo As String
    On Error Resume Next
    idLoc = Forms!LocalitàDati!IdLocalità
    criterio = "IdLocalità=" & idLoc & " AND Turno=" & Turno
    testo = testo & OrarioJson("apertura", DLookup("AperturaVasca", "LocalitàTurni", criterio))
    testo = testo & OrarioJson("inizio", DLookup("InizioGare", "LocalitàTurni", criterio))
    testo = testo & OrarioJson("fine", DMax("FinePrevista", "PTSequenza", "IdManifestazione=" & idLoc & " AND Turno=" & Turno))
    OrariTurnoJson = testo
End Function

' ,"chiave":"hh:nn"  se il valore e' un orario, altrimenti niente
Private Function OrarioJson(ByVal chiave As String, ByVal valore As Variant) As String
    If IsDate(valore) Then OrarioJson = "," & CoppiaJson(chiave, Format$(valore, "hh\:nn"))
End Function

' Orario previsto di inizio di ogni gara, dalla previsione tempi: la prima
' serie (SerieCrono) della gara nella sequenza calcolata (PTSequenza).
' Restituisce un dizionario IdGaraLocalità -> "hh:nn"; vuoto se la
' previsione non c'e' o non e' leggibile.
Private Function OrariPrevistiGare() As Object
    Dim d As Object, rs As Object, idLoc As Long, sql As String
    Set d = CreateObject("Scripting.Dictionary")
    Set OrariPrevistiGare = d
    On Error GoTo Fine
    If Not TabellaPresente("PTSequenza") Then Exit Function   ' previsione tempi mai usata
    idLoc = Forms!LocalitàDati!IdLocalità
    sql = "SELECT X.IdGaraLocalità, Min(S.InizioPrevisto) AS Ora FROM PTSequenza AS S INNER JOIN (" & _
          "SELECT G.Turno, R.SerieCrono, G.IdGaraLocalità FROM GareLocalità AS G INNER JOIN MeetingIscrizioni AS R " & _
          "ON G.IdGaraLocalità=R.IdGaraLocalità WHERE G.IdLocalità=" & idLoc & " AND R.SerieCrono>0 " & _
          "UNION SELECT G.Turno, R.SerieCrono, G.IdGaraLocalità FROM GareLocalità AS G INNER JOIN Staffette AS R " & _
          "ON G.IdGaraLocalità=R.IdGaraLocalità WHERE G.IdLocalità=" & idLoc & " AND R.SerieCrono>0" & _
          ") AS X ON (S.Turno=X.Turno) AND (S.SerieCrono=X.SerieCrono) " & _
          "WHERE S.IdManifestazione=" & idLoc & " AND S.Tipo<>'Pausa' AND S.InizioPrevisto Is Not Null " & _
          "GROUP BY X.IdGaraLocalità"
    Set rs = CurrentDb.OpenRecordset(sql, dbOpenSnapshot)
    Do Until rs.EOF
        If IsDate(rs!ora) Then d(CStr(rs!IdGaraLocalità)) = Format$(rs!ora, "hh\:nn")
        rs.MoveNext
    Loop
Fine:
    If Err.Number <> 0 Then RegistraEvento "modPubblicazioneWeb.OrariPrevistiGare", "Previsione tempi non letta: " & Err.Description
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close
End Function

' Link aggiuntivi della manifestazione (startlist, pdf...) come nella classica.
Private Function DocumentiJson() As String
    Dim qdf As Object, rs As Object, testo As String, Percorso As String, Tipo As String
    On Error GoTo Fine
    Set qdf = CurrentDb.QueryDefs("qryLinkWebAggiuntivi")
    qdf.Parameters("[forms]![LocalitàDati]![IdLocalità]").Value = Forms!LocalitàDati!IdLocalità
    Set rs = qdf.OpenRecordset(dbOpenSnapshot)
    Do Until rs.EOF
        Percorso = Nz(rs!LinkPath, "")
        If Len(Percorso) > 0 Then
            Tipo = ""
            If InStrRev(Percorso, ".") > 0 Then Tipo = mID$(Percorso, InStrRev(Percorso, ".") + 1)
            If Len(Tipo) > 5 Then Tipo = "link"
            ' I link della classica sono relativi alla radice del sito; la pagina
            ' v2 sta due livelli sotto (/dbmaster/<cartella gara>/): "../../".
            If InStr(Percorso, "://") = 0 And Left$(Percorso, 1) <> "/" Then Percorso = "../../" & Percorso
            testo = testo & IIf(Len(testo) > 0, ",", "") & vbCrLf & "{" & CoppiaJson("titolo", Nz(rs!LinkDesc, Percorso)) & _
                    "," & CoppiaJson("href", Percorso) & "," & CoppiaJson("tipo", LCase$(Tipo)) & "}"
        End If
        rs.MoveNext
    Loop
Fine:
    If Err.Number <> 0 Then RegistraEvento "modPubblicazioneWeb.DocumentiJson", Err.Description
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close
    DocumentiJson = testo
End Function

Private Function ClassificheJson(ByVal cartella As String) As String
    Dim rs As Object, testo As String, NomeFile As String, Codice As Variant
    On Error GoTo Fine
    ' classifiche societa' gia' pubblicate: master, agonisti, performance
    For Each Codice In Array("01", "02", "03")
        NomeFile = IdClassificaSocieta(Codice)
        If Dir(cartella & "cl_" & NomeFile & ".js") <> "" Then
            testo = testo & IIf(Len(testo) > 0, ",", "") & "{" & CoppiaJson("id", NomeFile) & "," & CoppiaJson("titolo", TitoloClassificaSocieta(Codice)) & "}"
        End If
    Next Codice
    ' 26/12/2026: classifiche combinate a punti pubblicate, se il loro file e'
    ' stato scritto (PubblicaClassificheCombinateV2, qui sotto)
    Set rs = CurrentDb.OpenRecordset("SELECT Numero, Descrizione FROM ClassificheCombinate WHERE Pubblicata=True AND IdLocalità=" & _
                                     Forms!LocalitàDati!IdLocalità & " ORDER BY Numero", dbOpenSnapshot)
    Do Until rs.EOF
        NomeFile = "combinata" & rs!Numero
        If Dir(cartella & "cl_" & NomeFile & ".js") <> "" Then
            testo = testo & IIf(Len(testo) > 0, ",", "") & "{" & CoppiaJson("id", NomeFile) & "," & CoppiaJson("titolo", Nz(rs!Descrizione, "")) & "}"
        End If
        rs.MoveNext
    Loop
Fine:
    If Err.Number <> 0 Then RegistraEvento "modPubblicazioneWeb.ClassificheJson", Err.Description
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close
    ClassificheJson = testo
End Function


' =============================================================================
'  CLASSIFICHE COMBINATE A PUNTI (26/12/2026, modClassificheCombinate)
' =============================================================================

' Chiamata da ClCombPubblicaOnline (creazione dell'indice online): scrive e
' carica un file cl_combinataN.js per ogni definizione con "Pubblicata" = Si'.
' La pagina (ris.js) le mostra come la classifica societa', con una scheda per
' sesso. L'indice meeting.js lo riscrive subito dopo PreparaPubblicazioneV2.
Public Function PubblicaClassificheCombinateV2(ByVal idLoc As Long) As Boolean
    Dim cartella As String, NomeFile As String, n As Integer, canale As Integer
    Dim nomi() As String, quanti As Integer
    On Error GoTo errore

    If Len(CartellaGara()) = 0 Then Exit Function         ' v2 spenta per questa manifestazione
    If Not DatiLocaliPronti() Then Exit Function          ' elenco gare e file delle gare gia' online
    cartella = CartellaDatiLocale()
    CreaCartella cartella
    For n = 1 To CLCOMB_MAX
        NomeFile = "cl_combinata" & n & ".js"
        If Dir(cartella & NomeFile) <> "" Then Kill cartella & NomeFile
        If ClCombDaPubblicare(idLoc, n) Then
            If ClCombCalcola(idLoc, n) Then
                canale = FreeFile
                Open cartella & NomeFile For Output As #canale
                Print #canale, "RIS.classifica({" & CoppiaJson("id", "combinata" & n) & "," & CoppiaJson("titolo", ClCombDescrizione()) & "," & _
                               CoppiaJson("sottotitolo", ClCombElencoGare()) & "," & CoppiaJson("aggiornato", OraJson()) & "," & vbCrLf & _
                               """colonne"":[" & ColonneCombinataJson() & "]," & vbCrLf & _
                               """gruppi"":[" & GruppiCombinataJson() & "]});"
                Close #canale
                canale = 0
                ReDim Preserve nomi(0 To quanti)
                nomi(quanti) = NomeFile
                quanti = quanti + 1
            End If
        End If
    Next n
    If quanti > 0 Then
        If Not InviaFtp(cartella, nomi, CartellaDatiRemota()) Then Exit Function
    End If
    PubblicaClassificheCombinateV2 = True
    Exit Function
errore:
    If canale <> 0 Then Close #canale
    SegnalaErrore "PubblicaClassificheCombinateV2", Err.Description
End Function

' Colonne della tabella: [campo, etichetta, nascosta sul telefono].
' Una colonna per gara, con punti e tempo.
Private Function ColonneCombinataJson() As String
    Dim g As Integer
    ColonneCombinataJson = "[""pos"",""Pos."",false],[""atleta"",""Atleta"",false],[""anno"",""Anno"",false]," & _
                           "[""cat"",""Cat."",false],[""soc"",""Società"",false]"
    For g = 1 To ClCombNumGare()
        ColonneCombinataJson = ColonneCombinataJson & ",[""g" & g & """," & TestoJson(ClCombNomeGara(g)) & ",false]"
    Next g
    ColonneCombinataJson = ColonneCombinataJson & ",[""tot"",""Totale"",false]"
End Function

' Un gruppo (scheda) per ogni sesso con atleti in classifica.
Private Function GruppiCombinataJson() As String
    Dim Sesso As Variant, k As Long, g As Integer, riga As String, righe As String
    For Each Sesso In Array("F", "M")
        If ClCombQuanti(Sesso) > 0 Then
            righe = ""
            For k = 1 To ClCombQuanti(Sesso)
                riga = CoppiaJson("pos", ClCombCampo(Sesso, k, "pos")) & "," & CoppiaJson("atleta", ClCombCampo(Sesso, k, "atleta")) & "," & _
                       CoppiaJson("anno", ClCombCampo(Sesso, k, "anno")) & "," & CoppiaJson("cat", ClCombCampo(Sesso, k, "cat")) & "," & _
                       CoppiaJson("soc", ClCombCampo(Sesso, k, "soc"))
                For g = 1 To ClCombNumGare()
                    riga = riga & "," & CoppiaJson("g" & g, ClCombCampo(Sesso, k, "g" & g))
                Next g
                righe = righe & IIf(k > 1, ",", "") & vbCrLf & "{" & riga & "," & CoppiaJson("tot", ClCombCampo(Sesso, k, "tot")) & "}"
            Next k
            GruppiCombinataJson = GruppiCombinataJson & IIf(Len(GruppiCombinataJson) > 0, ",", "") & vbCrLf & _
                                  "{" & CoppiaJson("titolo", IIf(Sesso = "F", "Femmine", "Maschi")) & ",""righe"":[" & righe & "]}"
        End If
    Next Sesso
End Function


' =============================================================================
'  CLASSIFICA SOCIETA'
' =============================================================================

' Chiamata da Nuoto.ClassificaSocietaWeb dopo la pagina classica, solo se
' la manifestazione pubblica la classifica societa' sul web (ClSocietaWeb).
' Stessa query della classica (QryClassificaSocietà, parametri dalle maschere
' aperte risolti con Eval) e stessa regola: si pubblicano le righe con
' piazzamento, divise per fascia quando le fasce sono usate (IdFascia > 0).
'   Titolo = tipo di classifica e momento, come la classica
'            (es. "PUNTI TABELLARI dopo 100 SL M ...", "... FINALE")
'   codice = quale classifica: "01" master, "02" agonisti, "03" performance
'            (le prime due cifre del file della classica). Ognuna ha il suo
'            file e la sua voce nella pagina.
Public Function PubblicaClassificaSocietaV2(Optional ByVal Titolo As String = "", Optional ByVal Codice As String = "01") As Boolean
    Dim qdf As Object, prm As Object, rs As Object
    Dim gruppi As String, righe As String
    Dim fasciaCorrente As Variant, titoloGruppo As String
    Dim primoGruppo As Boolean, gruppoAperto As Boolean
    Dim cartella As String, NomeFile As String, canale As Integer
    On Error GoTo errore

    If Len(CartellaGara()) = 0 Then Exit Function         ' v2 spenta per questa manifestazione
    If Not DatiLocaliPronti() Then Exit Function          ' elenco gare e file delle gare gia' online
    cartella = CartellaDatiLocale()
    CreaCartella cartella
    NomeFile = "cl_" & IdClassificaSocieta(Codice) & ".js"
    primoGruppo = True

    If DCount("Società", "QryClassificaSocietà", "Punteggio > 0") > 0 Then
        Set qdf = CurrentDb.QueryDefs("QryClassificaSocietà")
        For Each prm In qdf.Parameters
            prm.Value = Eval(prm.Name)
        Next prm
        Set rs = qdf.OpenRecordset(dbOpenSnapshot)
        fasciaCorrente = Null
        Do Until rs.EOF
            If Not IsNull(rs!Piazzamento) Then
                ' nuovo gruppo al cambio di fascia (o al primo record)
                If Not gruppoAperto Or Nz(rs!IdFascia, 0) <> Nz(fasciaCorrente, -1) Then
                    If gruppoAperto Then gruppi = gruppi & righe & "]}"
                    fasciaCorrente = Nz(rs!IdFascia, 0)
                    titoloGruppo = ""
                    If Nz(rs!IdFascia, 0) > 0 Then titoloGruppo = Nz(rs!DescFascia, "")
                    gruppi = gruppi & IIf(primoGruppo, "", ",") & vbCrLf & "{" & CoppiaJson("titolo", titoloGruppo) & ",""righe"":["
                    righe = ""
                    primoGruppo = False
                    gruppoAperto = True
                End If
                righe = righe & IIf(Len(righe) > 0, ",", "") & vbCrLf & RigaSocietaJson(rs)
            End If
            rs.MoveNext
        Loop
        If gruppoAperto Then gruppi = gruppi & righe & "]}"
        rs.Close
    End If
    Set rs = Nothing

    canale = FreeFile
    Open cartella & NomeFile For Output As #canale
    Print #canale, "RIS.classifica({" & CoppiaJson("id", IdClassificaSocieta(Codice)) & "," & CoppiaJson("titolo", TitoloClassificaSocieta(Codice)) & "," & _
                   CoppiaJson("sottotitolo", Trim$(Titolo)) & "," & CoppiaJson("aggiornato", OraJson()) & "," & vbCrLf & _
                   """colonne"":[[""pos"",""Pos."",false],[""soc"",""Società"",false],[""reg"",""Reg."",true]," & _
                   "[""punti"",""Punti"",false],[""oro"",""Oro"",true],[""arg"",""Arg."",true],[""bro"",""Bro."",true]," & _
                   "[""gare"",""Gare"",true],[""media"",""Media"",true]]," & vbCrLf & _
                   """gruppi"":[" & gruppi & vbCrLf & "]});"
    Close #canale
    canale = 0

    If Not ScriviMeetingJs() Then Exit Function
    If Not InviaFtp(cartella, Array(NomeFile, "meeting.js"), CartellaDatiRemota()) Then Exit Function
    PubblicaClassificaSocietaV2 = True
    Exit Function
errore:
    If canale <> 0 Then Close #canale
    SegnalaErrore "PubblicaClassificaSocietaV2", Err.Description
End Function

' Nome interno (id nella pagina e nome del file cl_<id>.js) della classifica
' societa' con quel codice. Il master resta "societa", come prima.
Private Function IdClassificaSocieta(ByVal Codice As String) As String
    Select Case Codice
        Case "02": IdClassificaSocieta = "societa_agonisti"
        Case "03": IdClassificaSocieta = "societa_performance"
        Case Else: IdClassificaSocieta = "societa"
    End Select
End Function

' Titolo mostrato nella nuova pagina per la classifica con quel codice.
Private Function TitoloClassificaSocieta(ByVal Codice As String) As String
    Select Case Codice
        Case "02": TitoloClassificaSocieta = "Classifica società agonisti"
        Case "03": TitoloClassificaSocieta = "Classifica società performance"
        Case Else: TitoloClassificaSocieta = "Classifica società"
    End Select
End Function

' Una riga della classifica societa' (campi di QryClassificaSocietà).
Private Function RigaSocietaJson(ByVal rs As Object) As String
    RigaSocietaJson = "{" & CoppiaJson("pos", CStr(Nz(rs!Piazzamento, ""))) & "," & _
                      CoppiaJson("soc", Nz(rs!Società, "")) & "," & _
                      CoppiaJson("reg", Nz(rs!Reg, "")) & "," & _
                      CoppiaJson("punti", Format$(Nz(rs!Punteggio, 0), "0.00")) & "," & _
                      CoppiaJson("oro", CStr(Nz(rs!Oro, 0))) & "," & _
                      CoppiaJson("arg", CStr(Nz(rs!Argento, 0))) & "," & _
                      CoppiaJson("bro", CStr(Nz(rs!Bronzo, 0))) & "," & _
                      CoppiaJson("gare", CStr(Nz(rs!GareDisputate, 0))) & "," & _
                      CoppiaJson("media", Nz(rs!Media, "")) & "," & _
                      CoppiaJson("note", Nz(rs!Note, "")) & "}"
End Function


' =============================================================================
'  LINK NELL'INDICE CLASSICO
' =============================================================================

' Riga HTML con il link alla nuova pagina, stampata da Nuoto.IndiceTurniHtml
' nella pagina classica <codice>.htm, di cui e' l'unica voce
' (che sta nella radice del sito, quindi il link parte da dbmaster/...).
Public Function LinkPubblicazioneV2Html() As String
    LinkPubblicazioneV2Html = "<a class='list-group-item list-group-item-action list-group-item-success' href='" & _
        CARTELLA_PROGRAMMA & "/" & CartellaGara() & "/index.htm'><i class='icon-swimmer'></i>&nbsp;&nbsp;&nbsp;" & _
        "<b>NUOVA PAGINA RISULTATI</b>: batterie, ricerca atleta e aggiornamento automatico</a>"
End Function


' =============================================================================
'  INVIO FTP
' =============================================================================

' Carica uno o piu' file della stessa cartella locale nella cartella remota
' indicata (relativa alla cartella del profilo FTP; "" = radice), senza
' messaggi. In caso di errore lo segnala con SegnalaErrore e restituisce False.
Private Function InviaFtp(ByVal cartellaLocale As String, ByVal nomiFile As Variant, ByVal cartellaRemota As String) As Boolean
    Dim motivo As String
    If UploadFTPElenco(cartellaLocale, nomiFile, cartellaRemota, True, motivo) Then
        InviaFtp = True
    Else
        SegnalaErrore "InviaFtp", motivo
    End If
End Function


' =============================================================================
'  RISULTATI PROVVISORI PER BATTERIA  (27/12/2026, da DBMeeting)
' =============================================================================
' Scopo (richiesta di Fabio): vedere online i risultati batteria per batteria
' appena DBCrono li ha trasferiti, SENZA aspettare la fine della gara e la
' Stampa risultati. La classifica progressiva della gara non serve: conta il
' risultato della singola batteria.
'
' Come si usa: dopo aver trasferito da DBCrono una o piu' batterie,
'   - dalle maschere dei risultati (individuali e staffette) il pulsante
'     "Batterie online" pubblica SOLO la gara aperta nella maschera
'     (modAzioniRisultati.AzioneBatterieOnline);
'   - da menu la funzione PubblicaBatterieProvvisorie (Azione
'     =PubblicaBatterieProvvisorie()) pubblica TUTTE le gare in corso.
' Si sceglie quindi quando fare la ricognizione e la pubblicazione: niente
' timer, niente automatismi.
'
' Cosa fa:
'   1. cerca, tra le gare dell'indice online (tabella IndiceGare, preparata
'      da CreaIndiceOnline), quelle NON ancora stampate (GareLocalità.Stampato
'      = No) che hanno almeno un tempo (MeetingIscrizioni.TempoGara > 0);
'   2. per ognuna scrive il file dati della gara (stesso nome del file della
'      stampa ufficiale) con stato "provvisorio": solo le batterie gia'
'      disputate (SerieCrono con almeno un tempo), con batteria, corsia,
'      tempo (o descrizione della squalifica) e passaggi. Nessun piazzamento,
'      punto o record: la posizione nella batteria la calcola la pagina web;
'   3. se il file e' identico a quello gia' pubblicato non lo rimanda; se la
'      gara e' gia' online come UFFICIALE non la tocca, anche se nel frattempo
'      e' tornata "non stampata" (risultato modificato o ritrasferito da
'      DBCrono): per aggiornarla si ristampa;
'   4. riscrive meeting.js (la gara compare "in corso" nell'indice) e invia
'      tutto con un solo collegamento FTP.
' La Stampa risultati resta com'era: a gara finita scrive il file con stato
' "ufficiale" e lo stesso nome, che prende il posto del provvisorio.
'
' Dati letti: QryRisultati (individuali) e MeetingStaffette (staffette),
' filtrate sulla gara e sul sesso della riga di IndiceGare: in DBMaster ogni
' file gara contiene tutte le categorie di un sesso, come i file ufficiali.
' Si usa una query temporanea non salvata (CreateQueryDef ""): nessun oggetto
' nuovo nel database, niente conflitti nel Merge build. Non si scrive NULLA nel
' backend.
'
' Escluse: gare Giovanissimi e australiane. Assenti (EsitoGara = 2 in
' DBMaster, che e' anche il valore di chi non ha ancora un risultato) esclusi
' come nei file ufficiali.
'
' Errori: come il resto della v2, nel registro (cartella Log) e con un
' messaggio, ma la gestione della gara non si ferma mai.

' (Costanti ESITO_ASSENTE e ESITO_SQUALIFICATO: in testa al modulo, perche'
' VBA ammette dichiarazioni solo prima della prima procedura.)

' Funzione da menu (Azione  =PubblicaBatterieProvvisorie()): tutte le gare.
' Con soloIdGaraLocalita (pulsante "Batterie online" delle maschere dei
' risultati) pubblica solo quella gara (IdGaraLocalità).
' Restituisce True se ha pubblicato almeno una gara.
Public Function PubblicaBatterieProvvisorie(Optional ByVal soloIdGaraLocalita As Long = 0) As Boolean
    Dim db As Object, rsGare As Object
    Dim cartella As String, sql As String
    Dim idGL As Long, Sesso As String, idLink As String, IdFile As String
    Dim Staffetta As Boolean               ' gara a staffetta
    Dim Titolo As String, righe As String
    Dim nAtleti As Long, nBatterie As Long
    Dim pubblicate As Collection, nomi() As String, voce As Variant
    Dim elenco As String, invariate As Long, i As Long
    Dim ufficiali As Long                  ' gare saltate perche' gia' online come ufficiali
    Dim fase As String
    On Error GoTo errore

    ' ---- controlli iniziali (messaggi all'operatore, nessun errore)
    If Not ManifestazioneAperta() Then
        MsgBox "Aprire prima la manifestazione.", vbExclamation, "Batterie provvisorie"
        Exit Function
    End If

    ' rev. 27/12/2026: le stesse batterie all'app Take Time (modTakeTime), solo se
    ' l'invio e' acceso. Sta qui, prima dei controlli della nostra pagina, perche'
    ' deve partire anche se la v2 e' spenta o il sito non risponde. Vale per il
    ' pulsante "Batterie online" (una gara) e per la voce di menu (tutte).
    If TakeTimeAttivo() Then Call TakeTimeSincronizza(soloIdGaraLocalita, True)
    If Len(CartellaGara()) = 0 Then
        MsgBox "La pubblicazione online (v2) non e' accesa per questa manifestazione." & vbCrLf & _
               "Accenderla dal menu (AttivaDisattivaPubblicazioneWebV2): prepara e invia anche l'indice.", _
               vbExclamation, "Batterie provvisorie"
        Exit Function
    End If
    Set db = CurrentDb                       ' tenuto in una variabile (vedi errore DAO 3420)
    If Not DatiLocaliPronti() Then Exit Function          ' elenco gare e file delle gare gia' online
    If Nz(DCount("*", "IndiceGare"), 0) = 0 Then
        MsgBox "L'indice online e' vuoto: lanciare prima CreaIndiceOnline.", vbExclamation, "Batterie provvisorie"
        Exit Function
    End If

    DoCmd.Hourglass True
    fase = "preparazione"
    cartella = CartellaDatiLocale()
    CreaCartella cartella
    Set pubblicate = New Collection

    ' ---- 1. gare candidate: nell'indice, non stampate, con almeno un tempo.
    ' Una riga per gara e sesso (le gare individuali miste hanno due righe in
    ' IndiceGare, F e M, ognuna col suo file, come nella stampa ufficiale).
    fase = "ricerca delle gare"
    ' Staffette: tempi in Staffette.TempoStaffetta invece che in
    ' MeetingIscrizioni.TempoGara; Distanze.Staffetta dice di che gara si tratta.
    sql = "SELECT I.IdGaraLocalità, I.Sesso, I.IdLink, I.Turno, I.GaraNum, D.Staffetta " & _
          "FROM (IndiceGare AS I INNER JOIN GareLocalità AS G ON I.IdGaraLocalità = G.IdGaraLocalità) " & _
          "INNER JOIN Distanze AS D ON G.IdGara = D.IdGara " & _
          "WHERE (G.Stampato = False Or G.Stampato Is Null) " & _
          "AND (G.Giovanissimi = False Or G.Giovanissimi Is Null) " & _
          "AND Left(G.IdGara, 3) <> 'Aus' " & _
          "AND (I.IdGaraLocalità IN (SELECT M.IdGaraLocalità FROM MeetingIscrizioni AS M WHERE M.TempoGara > 0) " & _
          "Or I.IdGaraLocalità IN (SELECT S.IdGaraLocalità FROM Staffette AS S WHERE S.TempoStaffetta > 0)) "
    ' solo la gara aperta nella maschera (pulsante "Batterie online")
    If soloIdGaraLocalita <> 0 Then sql = sql & "AND I.IdGaraLocalità = " & soloIdGaraLocalita & " "
    sql = sql & "ORDER BY I.Turno, I.GaraNum, I.Sesso"
    Set rsGare = db.OpenRecordset(sql, dbOpenSnapshot)

    Do Until rsGare.EOF
        idGL = rsGare!IdGaraLocalità
        Sesso = Nz(rsGare!Sesso, "")
        idLink = Nz(rsGare!idLink, "")
        IdFile = IdGaraV2(idLink)
        fase = "gara " & idLink

        ' ---- 2. righe delle batterie gia' disputate
        Staffetta = (Nz(rsGare!Staffetta, 0) <> 0)
        righe = RigheBatterieProvvisorie(db, idGL, Sesso, Staffetta, Titolo, nAtleti, nBatterie)

        If nAtleti > 0 Then
            ' ---- 3. invio solo se e' cambiato qualcosa rispetto al file gia' pubblicato,
            '         e mai sopra un file ufficiale (vedi intestazione della sezione)
            If FileGiaUfficiale(cartella & IdFile & ".js") Then
                ufficiali = ufficiali + 1
            ElseIf FileProvvisorioInvariato(cartella & IdFile & ".js", righe) Then
                invariate = invariate + 1
            Else
                If Len(Titolo) = 0 Then Titolo = IdFile
                ScriviFileGara cartella, IdFile, Titolo, Staffetta, nAtleti, nBatterie, righe, "provvisorio"
                pubblicate.Add Array(IdFile, Titolo, nBatterie)
            End If
        End If
        rsGare.MoveNext
    Loop
    rsGare.Close
    Set rsGare = Nothing

    ' ---- 4. indice e invio
    If pubblicate.Count = 0 Then
        DoCmd.Hourglass False
        If soloIdGaraLocalita <> 0 Then
            MsgBox MotivoGaraNonPubblicata(soloIdGaraLocalita, invariate, ufficiali), vbInformation, "Batterie online"
        ElseIf invariate > 0 Or ufficiali > 0 Then
            MsgBox "Le batterie disputate sono gia' tutte online.", vbInformation, "Batterie provvisorie"
        Else
            MsgBox "Nessuna batteria nuova da pubblicare." & vbCrLf & vbCrLf & _
                   "(Si pubblicano le gare dell'indice online non ancora stampate che hanno almeno un tempo.)", _
                   vbInformation, "Batterie provvisorie"
        End If
        Exit Function
    End If

    fase = "meeting.js"
    If Not ScriviMeetingJs() Then GoTo uscita
    ReDim nomi(0 To pubblicate.Count)
    i = 0
    For Each voce In pubblicate
        nomi(i) = voce(0) & ".js"
        elenco = elenco & "- " & voce(1) & " (" & voce(2) & IIf(voce(2) = 1, " batteria", " batterie") & ")" & vbCrLf
        i = i + 1
    Next voce
    nomi(i) = "meeting.js"
    fase = "invio FTP"
    If Not InviaFtp(cartella, nomi, CartellaDatiRemota()) Then GoTo uscita

    RegistraEvento "modPubblicazioneWeb.PubblicaBatterieProvvisorie", "Pubblicate " & pubblicate.Count & " gare provvisorie"
    PubblicaBatterieProvvisorie = True
    DoCmd.Hourglass False
    MsgBox "Pubblicate online come PROVVISORIE:" & vbCrLf & vbCrLf & elenco & _
           IIf(invariate > 0, vbCrLf & "Gia' aggiornate, non rimandate: " & invariate & vbCrLf, ""), _
           vbInformation, "Batterie provvisorie"
    Exit Function
uscita:
    ' meeting.js o FTP non riusciti: il dettaglio e' gia' nel registro (SegnalaErrore).
    ' Si cancellano i file locali appena scritti: cosi' la prossima pubblicazione
    ' non li trova "invariati" e li riscrive e rimanda.
    On Error Resume Next
    For Each voce In pubblicate
        Kill cartella & voce(0) & ".js"
    Next voce
    On Error GoTo 0
    DoCmd.Hourglass False
    MsgBox "Pubblicazione delle batterie NON completata (" & fase & ")." & vbCrLf & _
           "Il dettaglio e' nel registro (cartella Log). Riprovare piu' tardi:" & vbCrLf & _
           "le stesse batterie verranno riscritte e rimandate.", vbExclamation, "Batterie provvisorie"
    Exit Function
errore:
    DoCmd.Hourglass False
    SegnalaErrore "PubblicaBatterieProvvisorie", "(" & fase & ") " & Err.Description, True
    On Error Resume Next
    If Not rsGare Is Nothing Then rsGare.Close
End Function

' Righe JSON delle batterie gia' disputate di una gara (di un sesso).
' Una batteria (SerieCrono) e' "disputata" se almeno un suo atleta (o una
' sua squadra) ha un tempo: le batterie ancora da nuotare non compaiono.
' Restituisce le righe gia' separate da "," + a capo, come ScriviFileGara
' si aspetta; in uscita titolo, numero di righe e di batterie.
' Nomi, societa', categoria e titolo sono scritti come nei file ufficiali
' (PubblicaGareV2): la pagina riconosce "la mia societa'" dal testo.
'
' Colonne indicate una per una (non SELECT *): le due query hanno colonne
' ripetute (EsitoGara, OnLine).
Private Function RigheBatterieProvvisorie(ByVal db As Object, ByVal idGL As Long, ByVal Sesso As String, _
                                         ByVal Staffetta As Boolean, _
                                         ByRef Titolo As String, ByRef nAtleti As Long, ByRef nBatterie As Long) As String
    Dim qdf As Object, prm As Object, rs As Object
    Dim disputate As Object                ' Scripting.Dictionary SerieCrono -> True
    Dim numSerie As Long, Corsia As Long, tempoRiga As String
    Dim riga As String, testo As String, sql As String, fraz As String
    Dim campoTempo As String               ' TempoGara (individuali) o TempoStaffetta (staffette)

    Titolo = "": nAtleti = 0: nBatterie = 0
    Set disputate = CreateObject("Scripting.Dictionary")

    ' Query temporanea (non salvata). I parametri (riferimenti a maschere
    ' aperte, es. la manifestazione scelta) si risolvono con Eval, come in
    ' PubblicaGareV2.
    If Staffetta Then
        ' IndiceGare scrive "X" per le staffette miste, la tabella Staffette "Z"
        If Sesso = "X" Then Sesso = "Z"
        campoTempo = "TempoStaffetta"
        sql = "SELECT SerieCrono, Corsia, EsitoGara, CodiceSqualifica, Sigla, TempoStaffetta, TempoGaraTxt, " & _
              "GaraTxtRisultati, Società, DescCategoria, DescCategoria2, Registrazione, " & _
              "CodiceAtleta1, CodiceAtleta2, CodiceAtleta3, CodiceAtleta4, " & _
              "Atleta1Txt, Atleta2Txt, Atleta3Txt, Atleta4Txt, " & _
              "Passaggio1, Passaggio2, Passaggio3, DescStaffettone " & _
              "FROM MeetingStaffette WHERE IdGaraLocalità = " & idGL
    Else
        campoTempo = "TempoGara"
        sql = "SELECT SerieCrono, Corsia, EsitoGara, CodiceSqualifica, TempoGara, TempoGaraTxt, " & _
              "DescGara, DescSesso, Atleta, AnnoNascita, Società, DescCategoria, CodiceAtleta " & _
              "FROM QryRisultati WHERE IdGaraLocalità = " & idGL
    End If
    sql = sql & " AND Sesso = '" & Replace(Sesso, "'", "''") & "'" & _
          " AND SerieCrono > 0 AND EsitoGara <> " & ESITO_ASSENTE & _
          " ORDER BY SerieCrono, Corsia"
    Set qdf = db.CreateQueryDef("", sql)
    For Each prm In qdf.Parameters
        prm.Value = Eval(prm.Name)
    Next prm
    Set rs = qdf.OpenRecordset(dbOpenSnapshot)

    ' primo giro: quali batterie hanno almeno un tempo
    Do Until rs.EOF
        If Nz(rs.Fields(campoTempo).Value, 0) > 0 Then
            If Not disputate.Exists(CStr(rs!SerieCrono)) Then disputate.Add CStr(rs!SerieCrono), True
        End If
        rs.MoveNext
    Loop
    nBatterie = disputate.Count
    If nBatterie = 0 Then GoTo chiudi

    ' secondo giro: le righe delle batterie disputate
    rs.MoveFirst
    Do Until rs.EOF
        numSerie = Nz(rs!SerieCrono, 0)
        If disputate.Exists(CStr(numSerie)) Then
            Corsia = Nz(rs!Corsia, 0)
            If Corsia >= 98 Then Corsia = 0                 ' 98/99 = corsia non assegnata
            ' QryRisultati scrive il tempo con gli spazi ("00 27 92"): sul web
            ' si usano i punti. Se il tempo non c'e' resta la descrizione
            ' dell'esito ("Ritirato"), che non va toccata.
            tempoRiga = Trim$(Nz(rs!TempoGaraTxt, ""))
            If Nz(rs.Fields(campoTempo).Value, 0) > 0 Then tempoRiga = Replace(tempoRiga, " ", ".")
            If Nz(rs!EsitoGara, 0) = ESITO_SQUALIFICATO Then
                tempoRiga = DescrizioneSqualifica(Nz(rs!CodiceSqualifica, 0), tempoRiga)
            End If
            If Staffetta Then
                If Len(Titolo) = 0 Then Titolo = TitoloSenzaCategoria(Nz(rs!GaraTxtRisultati, ""))
                If Len(tempoRiga) = 0 Then tempoRiga = Nz(rs!Sigla, "")      ' es. "Rit."
                riga = "{" & CoppiaJson("pos", "") & _
                       "," & CoppiaJson("atleta", Nz(rs!Società, "")) & _
                       "," & CoppiaJson("soc", Nz(rs!Società, "")) & _
                       "," & CoppiaJson("tempo", tempoRiga) & _
                       "," & CoppiaJson("punti", "") & _
                       "," & CoppiaJson("cat", Nz(rs!DescCategoria, "") & " (" & Nz(rs!DescCategoria2, "") & ")")
                fraz = FrazionistiProvvisori(rs)
                If Len(fraz) > 0 Then riga = riga & "," & CoppiaJson("fraz", fraz)
                riga = riga & ",""batt"":" & numSerie & ",""corsia"":" & Corsia & _
                       PassaggiJson(idGL, "", Nz(rs!Registrazione, 0)) & "}"
            Else
                If Len(Titolo) = 0 Then Titolo = Trim$(Nz(rs!Descgara, "") & " " & Nz(rs!DescSesso, ""))
                riga = "{" & CoppiaJson("pos", "") & _
                       "," & CoppiaJson("atleta", UCase$(Nz(rs!Atleta, ""))) & _
                       "," & CoppiaJson("anno", Nz(rs!AnnoNascita, "")) & _
                       "," & CoppiaJson("soc", Nz(rs!Società, "")) & _
                       "," & CoppiaJson("tempo", tempoRiga) & _
                       "," & CoppiaJson("punti", "") & _
                       "," & CoppiaJson("cat", Trim$(Nz(rs!DescCategoria, ""))) & _
                       ",""batt"":" & numSerie & ",""corsia"":" & Corsia & _
                       PassaggiJson(idGL, Nz(rs!CodiceAtleta, "")) & "}"
            End If
            testo = testo & IIf(nAtleti > 0, "," & vbCrLf, "") & riga
            nAtleti = nAtleti + 1
        End If
        rs.MoveNext
    Loop

chiudi:
    rs.Close
    Set rs = Nothing
    Set qdf = Nothing
    RigheBatterieProvvisorie = testo
End Function

' Titolo di una staffetta senza la categoria:
'   "Mistaffetta 4x50 Stile Libero -- M120 (120-159)" -> "Mistaffetta 4x50 Stile Libero"
Private Function TitoloSenzaCategoria(ByVal t As String) As String
    If InStr(t, " -- ") > 0 Then t = Left$(t, InStr(t, " -- ") - 1)
    TitoloSenzaCategoria = Trim$(t)
End Function

' Frazionisti della staffetta con i loro parziali, nello stesso formato del
' campo Staffette.DescRido che la pagina sa leggere:
'   "ROSSI ANNA(00 32 10)-BIANCHI UGO(00 29 85)-..."
' DescRido pero' si aggiorna solo con la stampa (Nuoto.AggStaffetteRigaAtleti):
' qui si costruisce dai dati della riga, cosi' e' giusto anche prima della
' stampa e non si scrive nulla nel backend.
Private Function FrazionistiProvvisori(ByVal rs As Object) As String
    Dim i As Integer, testo As String
    Dim inizio As Double, arrivo As Double  ' tempo progressivo a inizio e fine frazione

    ' componenti non ancora indicati: la descrizione libera, se c'e'
    If Nz(rs!CodiceAtleta1, ATLETA_NON_INDICATO) = ATLETA_NON_INDICATO Then
        FrazionistiProvvisori = Nz(rs!DescStaffettone, "")
        Exit Function
    End If
    For i = 1 To 4
        If i = 4 Then
            arrivo = Nz(rs!TempoStaffetta, 0)
        Else
            arrivo = Nz(rs.Fields("Passaggio" & i).Value, 0)
        End If
        testo = testo & IIf(i > 1, "-", "") & Trim$(Nz(rs.Fields("Atleta" & i & "Txt").Value, ""))
        ' il parziale si scrive solo se ci sono tutti e due i tempi progressivi
        If arrivo > inizio And (i = 1 Or inizio > 0) Then testo = testo & "(" & ParzialeTxt(arrivo - inizio) & ")"
        inizio = arrivo
    Next i
    FrazionistiProvvisori = testo
End Function

' Secondi -> "mm ss cc" (es. 32.1 -> "00 32 10")
Private Function ParzialeTxt(ByVal secondi As Double) As String
    Dim c As Long
    c = CLng(secondi * 100)
    ParzialeTxt = Format$(c \ 6000, "00") & " " & Format$((c \ 100) Mod 60, "00") & " " & Format$(c Mod 100, "00")
End Function

' Motivo della squalifica (tabella Squalifiche) da mostrare al posto del
' tempo, come fa la stampa; se manca, il testo del tempo.
Private Function DescrizioneSqualifica(ByVal codSq As Long, ByVal altrimenti As String) As String
    Dim d As Variant
    On Error Resume Next
    d = DLookup("Squalifica", "Squalifiche", "CodiceSqualifica=" & codSq)
    If Len(Trim$(Nz(d, ""))) > 0 Then
        DescrizioneSqualifica = Trim$(d)
    ElseIf Len(Trim$(altrimenti)) > 0 Then
        DescrizioneSqualifica = Trim$(altrimenti)
    Else
        DescrizioneSqualifica = "Squalificato"
    End If
End Function

' True se il file della gara e' gia' un provvisorio con le stesse righe:
' in quel caso non serve riscriverlo ne' rimandarlo. Un file "ufficiale"
' (gara ristampata e poi ritrasferita da DBCrono, che rimette Stampato = No)
' non e' mai considerato invariato: torna provvisorio fino alla ristampa.
Private Function FileProvvisorioInvariato(ByVal NomeFile As String, ByVal righe As String) As Boolean
    Dim contenuto As String
    On Error GoTo Fine
    If Dir(NomeFile) = "" Then Exit Function
    If ValoreJson(PrimaRigaFile(NomeFile), "stato") <> "provvisorio" Then Exit Function
    contenuto = LeggiFileTesto(NomeFile)
    FileProvvisorioInvariato = (InStr(1, contenuto, vbCrLf & righe & vbCrLf, vbBinaryCompare) > 0)
Fine:
End Function

' True se il file della gara esiste gia' ed e' UFFICIALE (scritto dalla Stampa
' risultati). I file senza "stato" (prima del 27/12/2026) contano come
' ufficiali. Un file ufficiale non va mai sostituito da un provvisorio: per
' aggiornarlo si ristampa la gara (lo toglie anche AzzeraPubblicazioneWebV2).
Private Function FileGiaUfficiale(ByVal NomeFile As String) As Boolean
    On Error GoTo Fine
    If Dir(NomeFile) = "" Then Exit Function
    FileGiaUfficiale = (ValoreJson(PrimaRigaFile(NomeFile), "stato") <> "provvisorio")
Fine:
End Function

' Messaggio del pulsante "Batterie online" quando la gara aperta nella
' maschera non e' stata pubblicata: spiega il perche' all'operatore.
Private Function MotivoGaraNonPubblicata(ByVal idGL As Long, ByVal invariate As Long, ByVal ufficiali As Long) As String
    Dim m As String
    On Error Resume Next
    If ufficiali > 0 Then
        m = "Questa gara e' gia' online con i risultati UFFICIALI." & vbCrLf & _
            "Per aggiornarla usare Stampa risultati (con la casella Risultati web)."
    ElseIf invariate > 0 Then
        m = "Le batterie disputate di questa gara sono gia' tutte online."
    ElseIf Nz(DCount("*", "IndiceGare", "IdGaraLocalità = " & idGL), 0) = 0 Then
        m = "Questa gara non e' nell'indice online: lanciare prima CreaIndiceOnline."
    ElseIf CBool(Nz(DLookup("Stampato", "GareLocalità", "IdGaraLocalità = " & idGL), False)) Then
        m = "Questa gara risulta gia' stampata: per aggiornarla online usare Stampa risultati."
    Else
        m = "Nessuna batteria da pubblicare per questa gara." & vbCrLf & vbCrLf & _
            "Servono almeno un tempo e il numero di batteria (Crono)." & vbCrLf & _
            "Le gare Giovanissimi e le australiane non si pubblicano come provvisorie."
    End If
    MotivoGaraNonPubblicata = m
End Function


' =============================================================================
'  PERCORSI E NOMI
' =============================================================================

' AppoggioFile\web\dbmaster\  (stessa struttura del sito, per l'anteprima locale)
Private Function CartellaProgrammaLocale() As String
    CartellaProgrammaLocale = PercorsoDatabase & "AppoggioFile\web\" & CARTELLA_PROGRAMMA & "\"
End Function

' AppoggioFile\web\dbmaster\<cartella gara>\  (pagina e file dati della manifestazione)
Private Function CartellaDatiLocale() As String
    CartellaDatiLocale = CartellaProgrammaLocale() & CartellaGara() & "\"
End Function

' AppoggioFile\web\dbmaster\asset_risultati_v2\  (ris.css, ris.js, guscio.htm)
Private Function CartellaRisorseLocale() As String
    CartellaRisorseLocale = CartellaProgrammaLocale() & CARTELLA_RISORSE & "\"
End Function

' Cartella della gara sul sito, relativa alla cartella del profilo FTP: dbmaster/<cartella gara>
Private Function CartellaDatiRemota() As String
    CartellaDatiRemota = CARTELLA_PROGRAMMA & "/" & CartellaGara()
End Function

' Id della gara nei file v2, ricavato da IndiceGare.IdLink
' (OrdineImpianto-Turno-GaraNum-Gara-Sesso-Categoria, es. "1-1-13-4X100SL-F-A")
'   -> "t01-g13-4x100sl-f-a"  (minuscole, solo lettere, cifre e trattini).
' Lo stesso IdLink arriva sia dalla stampa (IdLinkHtml) sia da IndiceGare,
' quindi i due lati producono sempre lo stesso nome di file.
Private Function IdGaraV2(ByVal idLink As String) As String
    Dim parti() As String, resto As String, i As Long
    parti = Split(idLink, "-")
    If UBound(parti) >= 3 Then
        If IsNumeric(parti(1)) And IsNumeric(parti(2)) Then
            For i = 3 To UBound(parti)
                resto = resto & IIf(i > 3, "-", "") & parti(i)
            Next i
            IdGaraV2 = "t" & Format$(Val(parti(1)), "00") & "-g" & Format$(Val(parti(2)), "00") & "-" & SoloCaratteriId(resto)
            Exit Function
        End If
    End If
    IdGaraV2 = "t00-g00-" & SoloCaratteriId(idLink)      ' formato inatteso: nome comunque valido
End Function

Private Function SoloCaratteriId(ByVal s As String) As String
    Dim i As Long, c As String, r As String
    s = LCase$(s)
    For i = 1 To Len(s)
        c = mID$(s, i, 1)
        If (c >= "a" And c <= "z") Or (c >= "0" And c <= "9") Or c = "-" Then r = r & c
    Next i
    SoloCaratteriId = r
End Function

' Da  <a id="1-1-13-4X100SL-F-A"></a>  a  1-1-13-4X100SL-F-A
Private Function EstraiIdLink(ByVal html As String) As String
    Dim parti() As String
    parti = Split(html, """")
    If UBound(parti) >= 1 Then EstraiIdLink = parti(1) Else EstraiIdLink = html
End Function

' Etichetta corta per i bottoni dell'indice: "200SL F A"
Private Function BreveGara(ByVal Gara As String, ByVal Sesso As String, ByVal Categoria As String) As String
    BreveGara = Trim$(Gara & IIf(Sesso <> "Z" And Sesso <> "X" And Sesso <> "", " " & Sesso, "") & " " & Categoria)
End Function

' Titolo leggibile di una gara non ancora pubblicata, dal codice:
' "200SL","F","A" -> "200 Stile Libero Femmine A" ; "4X100MX" -> "Staffetta 4x100 Misti".
' Quando la gara e' pubblicata si usa invece il titolo della stampa (DescGara).
Private Function Titologara(ByVal Gara As String, ByVal Sesso As String, ByVal Categoria As String) As String
    Dim g As String, Distanza As String, Stile As String, i As Long
    g = UCase$(Trim$(Gara))
    i = 1
    Do While i <= Len(g)
        If InStr("0123456789X", mID$(g, i, 1)) = 0 Then Exit Do
        i = i + 1
    Loop
    Distanza = LCase$(Left$(g, i - 1))
    Select Case mID$(g, i)
        Case "SL": Stile = "Stile Libero"
        Case "DO", "DS": Stile = "Dorso"
        Case "RA": Stile = "Rana"
        Case "FA", "DF", "FF": Stile = "Farfalla"
        Case "MX", "MI", "MS": Stile = "Misti"
        Case Else: Stile = mID$(Gara, i)
    End Select
    If Len(Distanza) = 0 Then
        Titologara = Gara                                   ' codice non riconosciuto: com'e'
    Else
        Titologara = IIf(InStr(Distanza, "x") > 0, "Staffetta ", "") & Distanza & " " & Stile
    End If
    Select Case Sesso
        Case "F": Titologara = Titologara & " Femmine"
        Case "M": Titologara = Titologara & " Maschi"
        Case "Z", "X": Titologara = Titologara & " Misti"
    End Select
    If Len(Categoria) > 0 Then Titologara = Titologara & " " & Categoria
End Function

Private Function PeriodoTxt(ByVal p As String) As String
    Select Case UCase$(Left$(p, 1))
        Case "M": PeriodoTxt = "Mattina"
        Case "P": PeriodoTxt = "Pomeriggio"
        Case "S": PeriodoTxt = "Sera"
        Case Else: PeriodoTxt = p
    End Select
End Function


' =============================================================================
'  JSON E FILE DI TESTO (funzioni di servizio)
' =============================================================================

' "chiave":"valore" con il valore protetto
Private Function CoppiaJson(ByVal chiave As String, ByVal valore As Variant) As String
    CoppiaJson = """" & chiave & """:" & TestoJson(valore)
End Function

' Testo tra virgolette per JSON: raddoppia \ e ", toglie i caratteri di
' controllo (a capo, tabulazioni) che romperebbero il file.
Private Function TestoJson(ByVal valore As Variant) As String
    Dim s As String, i As Long, c As String, r As String
    s = Nz(valore, "") & ""
    s = Replace(s, "\", "\\")
    s = Replace(s, """", "\""")
    For i = 1 To Len(s)
        c = mID$(s, i, 1)
        If AscW(c) < 32 Then r = r & " " Else r = r & c
    Next i
    TestoJson = """" & r & """"
End Function

' Data e ora nel formato che legge ris.js: 20/12/2026 10:35:07
' (separatori scritti come caratteri fissi, indipendenti dalle impostazioni di Windows)
Private Function OraJson() As String
    OraJson = Format$(Now, "dd\/mm\/yyyy hh\:nn\:ss")
End Function

Private Function DataJson(ByVal d As Variant) As String
    If IsDate(d) Then DataJson = Format$(d, "dd\/mm\/yyyy")
End Function

' Valore di una chiave nella prima riga di un file dati (scritta da ScriviFileGara):
'   "titolo":"200 Stile..."  -> 200 Stile...   ;   "atleti":12 -> 12
Private Function ValoreJson(ByVal riga As String, ByVal chiave As String) As String
    Dim p As Long, q As Long, s As String
    p = InStr(riga, """" & chiave & """:")
    If p = 0 Then Exit Function
    p = p + Len(chiave) + 3
    If mID$(riga, p, 1) = """" Then
        ' testo: fino alla prossima virgoletta non preceduta da \
        q = p + 1
        Do While q <= Len(riga)
            If mID$(riga, q, 1) = """" And mID$(riga, q - 1, 1) <> "\" Then Exit Do
            q = q + 1
        Loop
        s = mID$(riga, p + 1, q - p - 1)
        ValoreJson = Replace(Replace(s, "\""", """"), "\\", "\")
    Else
        ' numero o true/false: fino alla virgola o alla graffa
        q = p
        Do While q <= Len(riga)
            If InStr(",}", mID$(riga, q, 1)) > 0 Then Exit Do
            q = q + 1
        Loop
        ValoreJson = Trim$(mID$(riga, p, q - p))
    End If
End Function

Private Function PrimaRigaFile(ByVal NomeFile As String) As String
    Dim canale As Integer, riga As String
    canale = FreeFile
    Open NomeFile For Input As #canale
    If Not EOF(canale) Then Line Input #canale, riga
    Close #canale
    PrimaRigaFile = riga
End Function

Private Function LeggiFileTesto(ByVal NomeFile As String) As String
    Dim canale As Integer
    canale = FreeFile
    Open NomeFile For Input As #canale
    LeggiFileTesto = Input$(LOF(canale), canale)
    Close #canale
End Function

' Crea la cartella e, se servono, quelle che la contengono.
Private Sub CreaCartella(ByVal cartella As String)
    Dim padre As String
    If Right$(cartella, 1) = "\" Then cartella = Left$(cartella, Len(cartella) - 1)
    If Len(cartella) < 3 Then Exit Sub                     ' radice del disco (es. C:)
    If Dir(cartella, vbDirectory) <> "" Then Exit Sub
    padre = Left$(cartella, InStrRev(cartella, "\") - 1)
    CreaCartella padre
    MkDir cartella
End Sub

Private Function ManifestazioneAperta() As Boolean
    On Error Resume Next
    ManifestazioneAperta = CurrentProject.AllForms("LocalitàDati").IsLoaded
End Function

' Errore della v2: sempre nel registro. Il messaggio compare ogni volta quando
' online c'e' solo la v2 (o con "sempre" = True, funzioni lanciate da menu);
' negli altri casi solo la prima volta nella sessione.
Private Sub SegnalaErrore(ByVal procedura As String, ByVal Descrizione As String, Optional ByVal sempre As Boolean = False)
    On Error Resume Next
    RegistraEvento "modPubblicazioneWeb." & procedura, Descrizione
    If sempre Or SoloPubblicazioneV2() Or Not mErroreGiaSegnalato Then
        mErroreGiaSegnalato = True
        MsgBox "Nuova pubblicazione risultati (v2): problema in " & procedura & "." & vbCrLf & vbCrLf & _
               Descrizione & vbCrLf & vbCrLf & _
               "La gestione della gara prosegue. Se l'invio online non e' riuscito va ripetuto:" & vbCrLf & _
               "ristampare la gara con la pubblicazione sul web, o rifare l'indice online.", _
               vbExclamation, "Pubblicazione risultati v2"
    End If
End Sub
