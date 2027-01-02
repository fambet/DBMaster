Attribute VB_Name = "modRisultatiGara"
Option Compare Database
Option Explicit
' =============================================================================
' modRisultatiGara   (versione DBMaster, 01/01/2027; nata in DBMeeting)
'
' SCOPO
'   Le REGOLE dei risultati delle gare individuali, in un posto solo, usate da
'   due maschere:
'     - RisultatiConRegistrazione  (un atleta alla volta: la "scheda")
'     - RisultatiPerBatteria       (tutta la batteria, come il cartellino)
'   Prima queste regole stavano dentro la scheda (evento CentGTxt_Exit): ora la
'   scheda le chiama da qui e quindi le due maschere si comportano uguale.
'
' COSA CONTIENE
'   1) InterpretaTempo / TestoTempoGara   tempo scritto dall'operatore <-> testo
'   2) ImpostaEsito                       assente, squalificato (anche ritirato), valida
'   3) CalcolaRisultato                   punti, primato, ora, esito dal tempo
'   4) CaricaBatteria / RileggiRiga       lettura dei dati (maschera per batteria)
'   5) SalvaRisultato                     scrittura di UN atleta
'      ConfermaBatteria                   assenze e ora quando si lascia la batteria
'   6) ScriviCorsia / ScambiaCorsie / SpostaInBatteria
'
' COME SI USA
'   La maschera riempie una variabile di tipo RisultatoGara con i dati
'   dell'atleta, chiama ImpostaEsito e/o CalcolaRisultato, che la modificano, e
'   poi riporta i valori nei propri campi (scheda) oppure chiama
'   SalvaRisultato (maschera per batteria).
'
' TABELLE (backend): MeetingIscrizioni (scritta), Passaggi (cancellati se
'   l'atleta diventa assente), GareLocalità.Stampato (torna a No).
'   Nessuna modifica alla struttura degli archivi.
'
' DIFFERENZE DA DBMEETING (stesso nome, stesse funzioni, regole dei master)
'   - codici di esito diversi (vedi costanti RG_*);
'   - punti dalla tabella dei tempi base per categoria (QryPunteggioTabellare);
'   - primati FIN (mondiale, europeo, italiano) e della manifestazione;
'   - il numero della batteria e' solo SerieCrono (la "Batteria" della scheda);
'   - piazzamento manuale (PiazzManuale) al posto dei punti manuali.
'
' NOTA SULL'ASSENZA
'   "Da inserire" e "assente" hanno lo stesso EsitoGara (2). Si distinguono
'   dall'ora della gara: se OraGara e' compilata l'assenza e' stata confermata,
'   se e' vuota o 0000 il risultato e' ancora da inserire.
'   La conferma avviene in tre modi (rev. 02/01/2027):
'     - l'operatore sceglie "assente" (ImpostaEsito);
'     - si passa ad un'altra batteria e in quella lasciata c'e' almeno un tempo
'       (ConfermaBatteria);
'     - DBCrono trasferisce i tempi della batteria.
'
' Solo late binding: recordset e comandi sono dichiarati As Object.
' =============================================================================

' ---- PARTE SPECIFICA DEL PROGRAMMA (valori di DBMaster) ---------------------
' Codici di MeetingIscrizioni.EsitoGara. ATTENZIONE: in DBMeeting assente e' 4.
Public Const RG_VALIDA As Long = 1
Public Const RG_SQUALIFICATO As Long = 3
Public Const RG_ASSENTE As Long = 2
' rev. 02/01/2027 (tracciato FIN Rev. 6): il ritirato non e' piu' un esito ma una
' squalifica, RG_SQUALIFICATO con codice SQ_RITIRATO (modTracciatoFin).
' Codici di MeetingIscrizioni.Primato (tabella TipoPrimati).
Public Const RG_PRIMATO_ITALIANO As Long = 1
Public Const RG_PRIMATO_EUROPEO As Long = 2
Public Const RG_PRIMATO_MONDIALE As Long = 3
Public Const RG_PRIMATO_MANIFESTAZIONE As Long = 4
' Gare fatte con cronometraggio NON automatico (TipoCrono diverso da "A"):
' secondi aggiunti al tempo solo per calcolare i punti di tabella.
Private Const RG_AGGIUNTA_MANUALE As Double = 0.2
' Record mancante in tabella: un tempo altissimo, cosi' il primo risultato della
' categoria diventa primato (come ha sempre fatto la scheda).
Private Const RG_NESSUN_RECORD As Double = 10000
' -----------------------------------------------------------------------------

' Corsie (righe) che la maschera per batteria puo' mostrare.
Public Const RG_MAX_RIGHE As Long = 10

' REGOLABILE: differenza dal tempo di iscrizione oltre la quale il tempo va
' verificato (0.2 = 20%).
Public Const RG_SCARTO_ISCRIZIONE As Double = 0.2

' Due tempi sono diversi se differiscono almeno di mezzo centesimo.
Private Const RG_TOLLERANZA As Double = 0.005

' Costanti DAO private (late binding).
Private Const RG_dbOpenDynaset As Long = 2
Private Const RG_dbOpenSnapshot As Long = 4
Private Const RG_dbFailOnError As Long = 128

' Tutto cio' che serve alle regole per UN atleta in UNA gara.
Public Type RisultatoGara
    ' --- chiave in MeetingIscrizioni
    idGaraLoc As Long
    codAtleta As String
    ' --- caratteristiche della gara e dell'atleta (solo lettura)
    CodGara As String             ' GareLocalità.IdGara (es. "50SL")
    SessoAtleta As String
    CodVasca As Long
    Categoria As String           ' Categorie.Categoria (punti e record manifestazione)
    CategoriaPrimato As String    ' MeetingIscrizioni.PrimatoCat (primati FIN)
    TipoAtleta As String          ' "M" master, "A" agonista
    Nazione As String             ' Regioni.Nazione della societa' ("ITA")
    Europea As Boolean            ' Regioni.Europea
    TipoCrono As String           ' GareLocalità.TipoCrono: "A" = automatico
    TipoPunti As Long             ' Località.TipoPunteggio: 1 = tabellare
    GaraConPunti As Boolean       ' GareLocalità.FlagPunteggio
    AtletaConPunti As Boolean     ' MeetingIscrizioni.FlagPunti
    InClassifica As Boolean       ' MeetingIscrizioni.GaraValida
    PiazzamentoManuale As Boolean ' MeetingIscrizioni.PiazzManuale
    SecondiIscrizione As Double
    ' --- risultato (modificato dalle regole)
    TOre As Long
    TMin As Long
    TSec As Long
    TCent As Long
    secondi As Double             ' TempoGara
    Esito As Long
    CodSqualifica As Long         ' MeetingIscrizioni.CodiceSqualifica
    OraDellaGara As String        ' "hhmm"
    PuntiGara As Double           ' Punteggio
    PuntiGara2 As Double          ' Punteggio2
    PuntiTabella As Single        ' PuntiTab
    Posizione As Long             ' Piazzamento
    PosizioneRegione As Long      ' PiazzamentoRegione
    PosizioneVeterani As Long     ' PiazzamentoVeterani
    PosizioneAssoluta As Long     ' PiazzAss
    CodPrimato As Long            ' Primato: 0 = nessuno (MAI vuoto, vedi SalvaRisultato)
    TempoPrimatoPrec As Single    ' PrimatoPrec: record battuto (0 = non c'era)
End Type

' Una riga della maschera per batteria: il risultato piu' i dati da mostrare.
Public Type RigaBatteria
    Risultato As RisultatoGara
    Nome As String
    anno As String
    NomeSocieta As String
    DescrizioneGara As String
    Corsia As Long
    crono As Long                 ' SerieCrono: numero della batteria nel turno
    FuoriGara As Boolean          ' MeetingIscritti.FuoriGara
    AssenteMeeting As Boolean     ' MeetingIscritti.Assente (assente da tutto)
    Rettificato As Boolean
    SecondiCrono As Double        ' TempoOrigine: tempo prima della rettifica
    EAustraliana As Boolean       ' tempi gestiti solo dalla scheda
    CorsieVasca As Long           ' GareLocalità.Corsie
    Registrazione As Variant      ' MeetingIscrizioni.Registrazione (serve ai passaggi)
    NotaSqualifica As String      ' precisazione della squalifica (modNotaSqualifica)
End Type


' =============================================================================
'  1) TEMPO SCRITTO DALL'OPERATORE
' =============================================================================

' -----------------------------------------------------------------------------
' InterpretaTempo
'   Accetta il tempo in due modi:
'   - solo cifre: le ULTIME DUE sono sempre i centesimi, le due prima i
'     secondi, poi i minuti e le ore
'         3450 -> 34,50     11315 -> 1:13,15     1020345 -> 1:02:03,45
'   - con separatori (qualsiasi segno): l'ultimo gruppo sono i centesimi; se ha
'     una sola cifra sono decimi
'         34,5 -> 34,50     1.13.15 -> 1:13,15
'   Casella vuota oppure soli zeri = tempo da togliere: True con tutto a 0.
'   Restituisce False, con il motivo in "motivo", se il tempo non e' valido.
' -----------------------------------------------------------------------------
Public Function InterpretaTempo(ByVal scritto As String, ByRef vOre As Long, ByRef vMin As Long, _
                                ByRef vSec As Long, ByRef vCent As Long, ByRef motivo As String) As Boolean
    Dim gruppi(1 To 4) As String      ' ore, minuti, secondi, centesimi
    Dim parti(1 To 9) As String
    Dim n As Long, i As Long, c As String, cifre As String, conSeparatori As Boolean

    vOre = 0: vMin = 0: vSec = 0: vCent = 0: motivo = ""
    scritto = Trim$(scritto)
    If Len(scritto) = 0 Then InterpretaTempo = True: Exit Function
    If Len(scritto) > 14 Then motivo = "Tempo troppo lungo.": Exit Function

    ' Divide in gruppi di cifre; qualunque altro segno e' un separatore.
    n = 1
    For i = 1 To Len(scritto)
        c = mID$(scritto, i, 1)
        If AscW(c) >= 48 And AscW(c) <= 57 Then           ' da 0 a 9
            parti(n) = parti(n) & c
            cifre = cifre & c
        ElseIf InStr(":.,;' -/" & Chr$(34), c) > 0 Then
            conSeparatori = True
            If Len(parti(n)) > 0 Then
                If n = 5 Then motivo = "Tempo non riconosciuto.": Exit Function
                n = n + 1
            End If
        Else
            motivo = "Nel tempo si possono scrivere solo cifre e separatori.": Exit Function
        End If
    Next i
    If Len(Replace(cifre, "0", "")) = 0 Then InterpretaTempo = True: Exit Function

    If Not conSeparatori Then
        ' Solo cifre: si prendono a coppie partendo da destra.
        If Len(cifre) < 3 Then motivo = "Tempo incompleto: le ultime due cifre sono sempre i centesimi.": Exit Function
        If Len(cifre) > 8 Then motivo = "Tempo troppo lungo.": Exit Function
        cifre = Right$("00000000" & cifre, 8)
        For i = 1 To 4
            gruppi(i) = mID$(cifre, i * 2 - 1, 2)
        Next i
    Else
        If Len(parti(n)) = 0 Then motivo = "Tempo incompleto: mancano i centesimi.": Exit Function
        If n < 2 Or n > 4 Then motivo = "Tempo non riconosciuto.": Exit Function
        If Len(parti(n)) = 1 Then parti(n) = parti(n) & "0"        ' un decimo = 10 centesimi
        For i = 1 To 4
            gruppi(i) = "0"
        Next i
        For i = 1 To n
            If Len(parti(i)) > 2 Then motivo = "Tempo non riconosciuto: ogni gruppo ha al massimo due cifre.": Exit Function
            gruppi(4 - n + i) = parti(i)
        Next i
    End If

    If CLng(gruppi(3)) > 59 Then motivo = "I secondi non possono superare 59.": Exit Function
    If CLng(gruppi(2)) > 59 Then motivo = "I minuti non possono superare 59: oltre l'ora scrivere anche le ore (1020345 = 1:02:03,45).": Exit Function
    If CLng(gruppi(1)) > 9 Then motivo = "Troppe ore: controllare il tempo.": Exit Function
    vOre = CLng(gruppi(1)): vMin = CLng(gruppi(2)): vSec = CLng(gruppi(3)): vCent = CLng(gruppi(4))
    InterpretaTempo = True
End Function

' Tempo in secondi -> testo per la maschera: 34,50   1:13,15   1:02:03,45
Public Function TestoTempoGara(ByVal secondiTot As Double) As String
    Dim Centesimi As Long, o As Long, m As Long, s As Long
    If secondiTot <= 0 Then Exit Function
    Centesimi = CLng(secondiTot * 100)
    o = Centesimi \ 360000
    m = (Centesimi \ 6000) Mod 60
    s = (Centesimi \ 100) Mod 60
    If o > 0 Then
        TestoTempoGara = o & ":" & Format$(m, "00") & ":" & Format$(s, "00")
    ElseIf m > 0 Then
        TestoTempoGara = m & ":" & Format$(s, "00")
    Else
        TestoTempoGara = CStr(s)
    End If
    TestoTempoGara = TestoTempoGara & "," & Format$(Centesimi Mod 100, "00")
End Function

' Mette il tempo nel risultato. Minuti oltre 59 (scheda: 65 minuti) diventano ore
' e minuti, perche' le stampe oltre l'ora scrivono ore e minuti separati.
Public Sub ImpostaTempo(ByRef r As RisultatoGara, ByVal vOre As Long, ByVal vMin As Long, _
                        ByVal vSec As Long, ByVal vCent As Long)
    If vMin > 59 Then
        vOre = vOre + vMin \ 60
        vMin = vMin Mod 60
    End If
    r.TOre = vOre: r.TMin = vMin: r.TSec = vSec: r.TCent = vCent
    r.secondi = vOre * 3600# + vMin * 60# + vSec + vCent / 100#
End Sub

' True se il tempo si discosta troppo da quello di iscrizione.
Public Function TempoDaVerificare(ByRef r As RisultatoGara) As Boolean
    If r.SecondiIscrizione > 0 And r.secondi > 0 Then
        TempoDaVerificare = (Abs(r.secondi - r.SecondiIscrizione) > r.SecondiIscrizione * RG_SCARTO_ISCRIZIONE)
    End If
End Function


' =============================================================================
'  2) ESITO
' =============================================================================

' True se l'ora della gara non e' compilata (vuota, 0 oppure 0000).
Public Function OraMancante(ByVal ora As String) As Boolean
    OraMancante = (Val(ora) = 0)
End Function

' True se l'atleta non ha ancora un risultato (vedi NOTA SULL'ASSENZA).
Public Function DaInserire(ByRef r As RisultatoGara) As Boolean
    DaInserire = (r.Esito = RG_ASSENTE And r.secondi = 0 And OraMancante(r.OraDellaGara))
End Function

' -----------------------------------------------------------------------------
' ImpostaEsito
'   Scelta dell'operatore: valida, squalificato, assente. Dopo va
'   SEMPRE chiamata CalcolaRisultato.
'   - l'assente perde il tempo; la squalifica lo conserva, tranne il ritirato
'     (codSq = SQ_RITIRATO), che non ha terminato la gara;
'   - codSq = tipo di squalifica (1 falsa partenza ... 6 nuotata e arrivo); se
'     manca si mette 1, come nella scheda.
' -----------------------------------------------------------------------------
Public Sub ImpostaEsito(ByRef r As RisultatoGara, ByVal nuovoEsito As Long, Optional ByVal codSq As Long = 0)
    r.Esito = nuovoEsito
    If nuovoEsito <> RG_VALIDA Then
        If nuovoEsito <> RG_SQUALIFICATO Or codSq = SQ_RITIRATO Then
            r.TOre = 0: r.TMin = 0: r.TSec = 0: r.TCent = 0: r.secondi = 0
        End If
        AzzeraPiazzamenti r
        If Not r.PiazzamentoManuale Then r.PuntiGara = 0
        If OraMancante(r.OraDellaGara) Then r.OraDellaGara = Format$(Now, "hhnn")
    End If
    If nuovoEsito = RG_SQUALIFICATO Then
        r.CodSqualifica = IIf(codSq > 0, codSq, 1)
    Else
        r.CodSqualifica = 0
    End If
End Sub

' Riporta l'atleta a "da inserire": niente tempo, niente esito confermato.
Public Sub AnnullaRisultato(ByRef r As RisultatoGara)
    r.TOre = 0: r.TMin = 0: r.TSec = 0: r.TCent = 0: r.secondi = 0
    r.Esito = RG_ASSENTE
    r.CodSqualifica = 0
    r.OraDellaGara = "0000"
    r.PuntiGara = 0
    AzzeraPiazzamenti r
End Sub

Private Sub AzzeraPiazzamenti(ByRef r As RisultatoGara)
    r.Posizione = 0
    r.PosizioneRegione = 0
    r.PosizioneVeterani = 0
    r.PosizioneAssoluta = 0
End Sub

Private Sub AzzeraPrimato(ByRef r As RisultatoGara)
    r.CodPrimato = 0
    r.TempoPrimatoPrec = 0
End Sub


' =============================================================================
'  3) CALCOLO (regole che stavano in RisultatiConRegistrazione.CentGTxt_Exit)
' =============================================================================

' -----------------------------------------------------------------------------
' CalcolaRisultato
'   Da chiamare dopo aver messo in r il tempo e/o l'esito.
'   AUSTRALIANA: niente punti ne' primati (tempi e piazzamento a mano).
'   SENZA TEMPO: punti, piazzamenti e primato a 0; una gara "valida" senza tempo
'   torna "da inserire" (assente, ora 0000), tranne se il piazzamento e' manuale.
'   CON TEMPO: mette l'ora se manca. Se non e' una squalifica la gara diventa
'   valida e si calcolano punti di tabella e primato.
'   Non chiede niente all'operatore e non scrive in archivio.
'   La stampa dei risultati ricalcola comunque punti e primati di tutta la gara.
' -----------------------------------------------------------------------------
Public Sub CalcolaRisultato(ByRef r As RisultatoGara)
    If r.CodGara Like "aus*" Then
        r.PuntiGara = 0: r.PuntiGara2 = 0: r.PuntiTabella = 0
        r.PosizioneRegione = 0: r.PosizioneVeterani = 0: r.PosizioneAssoluta = 0
        AzzeraPrimato r
        Exit Sub
    End If

    If r.secondi = 0 Then
        r.PuntiTabella = 0
        r.PuntiGara2 = 0
        AzzeraPrimato r
        If r.PiazzamentoManuale Then Exit Sub     ' decide l'operatore nella scheda
        r.PuntiGara = 0
        AzzeraPiazzamenti r
        If r.Esito = RG_VALIDA Then
            r.Esito = RG_ASSENTE
            r.OraDellaGara = "0000"
        End If
        Exit Sub
    End If

    ' rev. 02/01/2027: un ritirato a cui si scrive un tempo ha terminato la gara.
    If r.Esito = RG_SQUALIFICATO And r.CodSqualifica = SQ_RITIRATO Then
        r.Esito = RG_VALIDA
        r.CodSqualifica = 0
    End If

    If OraMancante(r.OraDellaGara) Then r.OraDellaGara = Format$(Now, "hhnn")
    If r.Esito = RG_SQUALIFICATO Then
        AzzeraPrimato r                           ' un tempo squalificato non e' primato
    Else
        r.Esito = RG_VALIDA
        r.CodSqualifica = 0
        CalcolaPunti r
        CalcolaPrimato r
    End If
End Sub

' True se l'archivio in uso e' quello della FIN (punti di tabella e primati).
Private Function ArchivioFin() As Boolean
    ArchivioFin = (Nz(Forms!inizio!Comitato, "") = "FIN")
End Function

' -----------------------------------------------------------------------------
' CalcolaPunti (solo FIN): punti di tabella = tempo base / tempo * 1000.
'   PuntiTab si calcola se la gara prevede il punteggio; Punteggio lo copia solo
'   se la manifestazione usa i punti tabellari e l'atleta concorre ai punti.
'   Gli agonisti in una manifestazione master non prendono punti.
' -----------------------------------------------------------------------------
Private Sub CalcolaPunti(ByRef r As RisultatoGara)
    Dim qdf As Object, rs As Object, TempoBase As Double, trovato As Boolean

    If Not ArchivioFin() Then Exit Sub
    If r.TipoAtleta <> "M" Then
        r.PuntiGara = 0
        r.PuntiGara2 = 0
        Exit Sub
    End If
    If Not r.GaraConPunti Then Exit Sub

    Set qdf = CurrentDb.QueryDefs("QryPunteggioTabellare")
    qdf.Parameters("CategoriaImp").Value = r.Categoria
    qdf.Parameters("SessoImp").Value = r.SessoAtleta
    qdf.Parameters("GaraImp").Value = r.CodGara
    qdf.Parameters("VascaImp").Value = r.CodVasca
    Set rs = qdf.OpenRecordset()
    If Not rs.EOF Then
        trovato = True
        TempoBase = Nz(rs.Fields("TempoBase").Value, 0)
    End If
    rs.Close
    Set rs = Nothing
    Set qdf = Nothing

    If Not trovato Then
        r.PuntiTabella = 0                        ' categoria senza tempo base
        r.PuntiGara = 0
        Exit Sub
    End If
    If TempoBase <= 0 Then
        r.PuntiTabella = 1000
    ElseIf r.TipoCrono = "A" Then
        r.PuntiTabella = Round(TempoBase / r.secondi * 1000, 2)
    Else
        r.PuntiTabella = Round(TempoBase / (r.secondi + RG_AGGIUNTA_MANUALE) * 1000, 2)
    End If
    If r.TipoPunti = 1 Then
        r.PuntiGara = IIf(r.AtletaConPunti And r.InClassifica, Round(r.PuntiTabella, 2), 0)
    End If
End Sub

' -----------------------------------------------------------------------------
' CalcolaPrimato: confronta il tempo con i record e riempie CodPrimato.
'   Solo atleti master. Ordine: record della manifestazione (se gestiti), poi
'   mondiale, europeo, italiano. Il mondiale vale per tutti, l'europeo per le
'   societa' di nazioni europee, l'italiano per quelle italiane.
'   Categorie FIN 17 e 20 (sotto i 25 anni): nessun primato.
' -----------------------------------------------------------------------------
Public Sub CalcolaPrimato(ByRef r As RisultatoGara)
    Dim manifestazione As Double, limite As Double

    AzzeraPrimato r
    If r.TipoAtleta <> "M" Or r.secondi = 0 Or r.Esito <> RG_VALIDA Then Exit Sub
    If r.CodGara Like "aus*" Then Exit Sub

    If ArchivioFin() And r.CategoriaPrimato <> "" And r.CategoriaPrimato <> "17" And r.CategoriaPrimato <> "20" Then
        limite = RecordFin("TempiRecordMondiali", r)
        If NonOltre(r.secondi, limite) Then
            r.CodPrimato = RG_PRIMATO_MONDIALE
        ElseIf r.Europea Then
            limite = RecordFin("TempiRecordEU", r)
            If NonOltre(r.secondi, limite) Then r.CodPrimato = RG_PRIMATO_EUROPEO
        End If
        If r.CodPrimato = 0 And r.Nazione = "ITA" Then
            limite = RecordFin("TempiRecordIT", r)
            If NonOltre(r.secondi, limite) Then r.CodPrimato = RG_PRIMATO_ITALIANO
        End If
        If r.CodPrimato > 0 And limite < RG_NESSUN_RECORD Then r.TempoPrimatoPrec = limite
    End If

    If Nz(Forms!LocalitàDati!GestioneRecord, False) And Len(Trim$(r.Categoria)) > 0 Then
        manifestazione = LeggiRecord("TempiRecord", "Gara = '" & r.CodGara & "' And Sesso = '" & r.SessoAtleta & _
                                     "' And Cat = '" & r.Categoria & "'")
        If NonOltre(r.secondi, manifestazione) Then
            r.CodPrimato = RG_PRIMATO_MANIFESTAZIONE
            r.CategoriaPrimato = r.Categoria
            r.TempoPrimatoPrec = IIf(manifestazione < RG_NESSUN_RECORD, manifestazione, 0)
        End If
    End If
End Sub

' Tempo uguale o migliore del record. Si confrontano al centesimo perche' tempi e
' record stanno in campi di precisione diversa (34,12 puo' valere 34,1199989).
Private Function NonOltre(ByVal Tempo As Double, ByVal limite As Double) As Boolean
    NonOltre = (CLng(Tempo * 100) <= CLng(limite * 100))
End Function

' Record FIN della gara per sesso, categoria e vasca dell'atleta.
Private Function RecordFin(ByVal tabella As String, ByRef r As RisultatoGara) As Double
    RecordFin = LeggiRecord(tabella, "Gara = '" & r.CodGara & "' And Sesso = '" & r.SessoAtleta & _
                            "' And IdCategoria = '" & r.CategoriaPrimato & "' And IdVasca = " & r.CodVasca)
End Function

Private Function LeggiRecord(ByVal tabella As String, ByVal condizione As String) As Double
    LeggiRecord = Nz(DLookup("TempoRecord", tabella, condizione), 0)
    If LeggiRecord = 0 Then LeggiRecord = RG_NESSUN_RECORD
End Function

' Testo del primato per le maschere ("" se non c'e').
Public Function TestoPrimato(ByRef r As RisultatoGara) As String
    Select Case r.CodPrimato
        Case RG_PRIMATO_ITALIANO: TestoPrimato = "record italiano"
        Case RG_PRIMATO_EUROPEO: TestoPrimato = "record europeo"
        Case RG_PRIMATO_MONDIALE: TestoPrimato = "record mondiale"
        Case RG_PRIMATO_MANIFESTAZIONE: TestoPrimato = "record manifestazione"
    End Select
End Function


' =============================================================================
'  4) LETTURA (maschera per batteria)
' =============================================================================

' Istruzione SELECT comune: un atleta per riga, con i soli dati che servono.
Private Function SqlRighe(ByVal condizione As String) As String
    SqlRighe = "SELECT I.[IdGaraLocalità] AS GaraLoc, I.CodiceAtleta, I.[Min], I.[Sec], I.[Cent], " & _
        "I.OreG, I.MinG, I.SecG, I.CentG, I.TempoGara, I.EsitoGara, I.CodiceSqualifica, I.NotaSqualifica, I.OraGara, " & _
        "I.Punteggio, I.Punteggio2, I.PuntiTab, I.Piazzamento, I.PiazzamentoRegione, I.PiazzamentoVeterani, " & _
        "I.PiazzAss, I.PiazzManuale, I.FlagPunti, I.GaraValida, I.Primato, I.PrimatoCat, I.PrimatoPrec, " & _
        "I.Corsia, I.SerieCrono, I.Registrazione, I.flagTempoRettificato, I.TempoOrigine, " & _
        "A.Atleta, A.AnnoNascita, A.Sesso AS SessoA, A.TipoAtleta AS TipoA, S.[Società] AS NomeSoc, " & _
        "N.Nazione, N.Europea, C.Categoria, G.IdGara, G.IdVasca, G.FlagPunteggio, G.TipoCrono, G.Corsie, " & _
        "L.TipoPunteggio, D.Descrizione & IIf(G.Sesso = 'Z', '', ' ' & G.Sesso) AS DescGara, " & _
        "T.Assente AS AssenteTutto, T.FuoriGara AS FuoriG " & _
        "FROM (((((((MeetingIscrizioni AS I " & _
        "INNER JOIN [GareLocalità] AS G ON I.[IdGaraLocalità] = G.[IdGaraLocalità]) " & _
        "INNER JOIN [Località] AS L ON G.[IdLocalità] = L.[IdLocalità]) " & _
        "INNER JOIN Distanze AS D ON G.IdGara = D.IdGara) " & _
        "INNER JOIN MeetingAtleti AS A ON I.CodiceAtleta = A.CodiceAtleta) " & _
        "LEFT JOIN [Società] AS S ON A.[CodSocietà] = S.[CodSocietà]) " & _
        "LEFT JOIN Regioni AS N ON S.Regione = N.Codice) " & _
        "LEFT JOIN Categorie AS C ON (A.TipoAtleta = C.TipoAtleta) AND (A.Sesso = C.Sesso) AND (A.AnnoNascita = C.AnnoNascita)) " & _
        "LEFT JOIN MeetingIscritti AS T ON (I.[IdLocalità] = T.[IdLocalità]) AND (I.CodiceAtleta = T.CodiceAtleta) " & _
        "WHERE " & condizione & " ORDER BY I.Corsia, A.Atleta"
End Function

' Riga del recordset -> riga della maschera.
Private Sub RiempiRiga(ByVal rs As Object, ByRef riga As RigaBatteria)
    Dim vuota As RigaBatteria
    riga = vuota
    With riga.Risultato
        .idGaraLoc = rs.Fields("GaraLoc").Value
        .codAtleta = rs.Fields("CodiceAtleta").Value
        .CodGara = Nz(rs.Fields("IdGara").Value, "")
        .SessoAtleta = Nz(rs.Fields("SessoA").Value, "")
        .CodVasca = Nz(rs.Fields("IdVasca").Value, 0)
        .Categoria = Nz(rs.Fields("Categoria").Value, "")
        .CategoriaPrimato = Nz(rs.Fields("PrimatoCat").Value, "")
        .TipoAtleta = Nz(rs.Fields("TipoA").Value, "")
        .Nazione = Nz(rs.Fields("Nazione").Value, "")
        .Europea = Nz(rs.Fields("Europea").Value, False)
        .TipoCrono = Nz(rs.Fields("TipoCrono").Value, "")
        .TipoPunti = Nz(rs.Fields("TipoPunteggio").Value, 0)
        .GaraConPunti = Nz(rs.Fields("FlagPunteggio").Value, False)
        .AtletaConPunti = Nz(rs.Fields("FlagPunti").Value, False)
        .InClassifica = Nz(rs.Fields("GaraValida").Value, False)
        .PiazzamentoManuale = Nz(rs.Fields("PiazzManuale").Value, False)
        .SecondiIscrizione = Nz(rs.Fields("Min").Value, 0) * 60# + Nz(rs.Fields("Sec").Value, 0) + Nz(rs.Fields("Cent").Value, 0) / 100#
        .TOre = Nz(rs.Fields("OreG").Value, 0)
        .TMin = Nz(rs.Fields("MinG").Value, 0)
        .TSec = Nz(rs.Fields("SecG").Value, 0)
        .TCent = Nz(rs.Fields("CentG").Value, 0)
        .secondi = Nz(rs.Fields("TempoGara").Value, 0)
        .Esito = Nz(rs.Fields("EsitoGara").Value, RG_ASSENTE)
        .CodSqualifica = Nz(rs.Fields("CodiceSqualifica").Value, 0)
        .OraDellaGara = Nz(rs.Fields("OraGara").Value, "")
        .PuntiGara = Nz(rs.Fields("Punteggio").Value, 0)
        .PuntiGara2 = Nz(rs.Fields("Punteggio2").Value, 0)
        .PuntiTabella = Nz(rs.Fields("PuntiTab").Value, 0)
        .Posizione = Nz(rs.Fields("Piazzamento").Value, 0)
        .PosizioneRegione = Nz(rs.Fields("PiazzamentoRegione").Value, 0)
        .PosizioneVeterani = Nz(rs.Fields("PiazzamentoVeterani").Value, 0)
        .PosizioneAssoluta = Nz(rs.Fields("PiazzAss").Value, 0)
        .CodPrimato = Nz(rs.Fields("Primato").Value, 0)
        .TempoPrimatoPrec = Nz(rs.Fields("PrimatoPrec").Value, 0)
    End With
    riga.Nome = Nz(rs.Fields("Atleta").Value, "")
    riga.anno = Nz(rs.Fields("AnnoNascita").Value, "")
    riga.NomeSocieta = Nz(rs.Fields("NomeSoc").Value, "")
    riga.DescrizioneGara = Nz(rs.Fields("DescGara").Value, "")
    riga.Corsia = Nz(rs.Fields("Corsia").Value, 0)
    riga.crono = Nz(rs.Fields("SerieCrono").Value, 0)
    riga.AssenteMeeting = Nz(rs.Fields("AssenteTutto").Value, False)
    riga.FuoriGara = Nz(rs.Fields("FuoriG").Value, False)
    riga.Rettificato = Nz(rs.Fields("flagTempoRettificato").Value, False)
    riga.SecondiCrono = Nz(rs.Fields("TempoOrigine").Value, 0)
    riga.EAustraliana = (riga.Risultato.CodGara Like "aus*")
    riga.CorsieVasca = Nz(rs.Fields("Corsie").Value, 0)
    riga.Registrazione = rs.Fields("Registrazione").Value
    riga.NotaSqualifica = Nz(rs.Fields("NotaSqualifica").Value, "")
End Sub

' -----------------------------------------------------------------------------
' CaricaBatteria
'   Mette in righe(1..10) gli atleti della batteria (numero crono del turno),
'   ordinati per corsia, e ne restituisce il numero TOTALE: se supera 10 chi
'   chiama deve avvisare, perche' quelli in piu' non entrano.
' -----------------------------------------------------------------------------
Public Function CaricaBatteria(ByVal idLoc As Long, ByVal numTurno As Long, ByVal numCrono As Long, _
                               ByRef righe() As RigaBatteria) As Long
    Dim rs As Object, n As Long
    Set rs = CurrentDb.OpenRecordset(SqlRighe("G.[IdLocalità] = " & idLoc & " AND G.Turno = " & numTurno & _
                                              " AND D.Staffetta = False AND I.SerieCrono = " & numCrono), RG_dbOpenSnapshot)
    Do While Not rs.EOF
        n = n + 1
        If n <= RG_MAX_RIGHE Then RiempiRiga rs, righe(n)
        rs.MoveNext
    Loop
    rs.Close
    CaricaBatteria = n
End Function

' Rilegge dall'archivio un solo atleta. False se non c'e' piu'.
Public Function RileggiRiga(ByVal idGaraLoc As Long, ByVal codAtleta As String, ByRef riga As RigaBatteria) As Boolean
    Dim rs As Object
    Set rs = CurrentDb.OpenRecordset(SqlRighe(CondizioneAtleta("I.", idGaraLoc, codAtleta)), RG_dbOpenSnapshot)
    If Not rs.EOF Then
        RiempiRiga rs, riga
        RileggiRiga = True
    End If
    rs.Close
End Function

' True se l'archivio (b) e' diverso da quanto mostrato (a): un'altra postazione
' o DBCrono hanno scritto nel frattempo.
Public Function RigaCambiata(ByRef a As RigaBatteria, ByRef b As RigaBatteria) As Boolean
    RigaCambiata = (Abs(a.Risultato.secondi - b.Risultato.secondi) >= RG_TOLLERANZA) _
                   Or a.Risultato.Esito <> b.Risultato.Esito _
                   Or a.Risultato.CodSqualifica <> b.Risultato.CodSqualifica _
                   Or a.Corsia <> b.Corsia Or a.crono <> b.crono
End Function


' =============================================================================
'  5) SCRITTURA DI UN ATLETA (maschera per batteria)
' =============================================================================

' -----------------------------------------------------------------------------
' SalvaRisultato
'   Scrive il risultato e fa quello che la scheda fa al salvataggio:
'   - se un tempo gia' presente e' stato cambiato lo segna come rettificato e
'     riallinea l'ultimo passaggio (modRettificheTempi), tranne Australiana;
'   - se l'atleta e' assente toglie i suoi passaggi;
'   - se la squalifica e' tolta o cambia tipo cancella la sua precisazione;
'   - la gara torna "non stampata" (Premiazioni la rielabora).
'   secondiPrima = TempoGara com'era prima della modifica.
'   True se ha scritto. Gli errori sono segnalati qui (GestisciErrore).
' -----------------------------------------------------------------------------
Public Function SalvaRisultato(ByRef r As RisultatoGara, ByVal secondiPrima As Double) As Boolean
    Dim rs As Object
    On Error GoTo errore

    Set rs = CurrentDb.OpenRecordset("SELECT * FROM MeetingIscrizioni WHERE " & _
                                     CondizioneAtleta("", r.idGaraLoc, r.codAtleta), RG_dbOpenDynaset)
    If rs.EOF Then
        rs.Close
        MsgBox "L'iscrizione non e' piu' presente in archivio.", vbExclamation, "Risultato non salvato"
        Exit Function
    End If
    rs.Edit
    ' 02/01/2027: la precisazione vale per la squalifica per cui e' stata scritta.
    ' Il confronto va fatto qui, prima di scrivere il nuovo esito.
    If Nz(rs.Fields("EsitoGara").Value, 0) <> r.Esito Or Nz(rs.Fields("CodiceSqualifica").Value, 0) <> r.CodSqualifica Then
        rs.Fields("NotaSqualifica").Value = Null
    End If
    rs.Fields("OreG").Value = r.TOre
    rs.Fields("MinG").Value = r.TMin
    rs.Fields("SecG").Value = r.TSec
    rs.Fields("CentG").Value = r.TCent
    rs.Fields("TempoGara").Value = r.secondi
    rs.Fields("EsitoGara").Value = r.Esito
    rs.Fields("CodiceSqualifica").Value = r.CodSqualifica
    If Len(r.OraDellaGara) > 0 Then rs.Fields("OraGara").Value = r.OraDellaGara
    rs.Fields("Punteggio").Value = r.PuntiGara
    rs.Fields("Punteggio2").Value = r.PuntiGara2
    rs.Fields("PuntiTab").Value = r.PuntiTabella
    rs.Fields("Piazzamento").Value = r.Posizione
    rs.Fields("PiazzamentoRegione").Value = r.PosizioneRegione
    rs.Fields("PiazzamentoVeterani").Value = r.PosizioneVeterani
    rs.Fields("PiazzAss").Value = r.PosizioneAssoluta
    ' Primato va SEMPRE scritto, 0 se non c'e': con il campo vuoto l'atleta non
    ' uscirebbe nella stampa dei risultati (legata alla tabella TipoPrimati).
    rs.Fields("Primato").Value = r.CodPrimato
    rs.Fields("PrimatoPrec").Value = r.TempoPrimatoPrec
    If r.CodPrimato = RG_PRIMATO_MANIFESTAZIONE Then rs.Fields("PrimatoCat").Value = r.CategoriaPrimato
    rs.Update
    rs.Close
    Set rs = Nothing
    SalvaRisultato = True                 ' il risultato e' scritto

    If secondiPrima > 0 And r.secondi > 0 And Not (r.CodGara Like "aus*") Then
        RegistraRettifica r.idGaraLoc, r.codAtleta, secondiPrima, r.secondi
    End If
    If r.Esito = RG_ASSENTE Then CancellaPassaggiAtleta r.idGaraLoc, r.codAtleta
    SegnaDaRistampare r.idGaraLoc
uscita:
    Set rs = Nothing
    Exit Function
errore:
    GestisciErrore "modRisultatiGara.SalvaRisultato", "Gara " & r.idGaraLoc & ", atleta " & r.codAtleta
    Resume uscita
End Function

' -----------------------------------------------------------------------------
' ScriviNotaSqualifica (02/01/2027)
'   Scrive la precisazione della squalifica ("" = la toglie). Solo se l'atleta
'   in archivio e' ancora squalificato. True se ha scritto.
' -----------------------------------------------------------------------------
Public Function ScriviNotaSqualifica(ByVal idGaraLoc As Long, ByVal codAtleta As String, ByVal Testo As String) As Boolean
    Dim db As Object, valore As String
    On Error GoTo errore
    valore = IIf(Len(Testo) > 0, "'" & Replace(Testo, "'", "''") & "'", "Null")
    Set db = CurrentDb
    db.Execute "UPDATE MeetingIscrizioni SET NotaSqualifica = " & valore & " WHERE " & _
               CondizioneAtleta("", idGaraLoc, codAtleta) & " AND EsitoGara = " & RG_SQUALIFICATO, RG_dbFailOnError
    If db.RecordsAffected = 0 Then
        MsgBox "L'atleta non risulta piu' squalificato: precisazione non salvata.", vbExclamation, "Precisazione squalifica"
        Exit Function
    End If
    SegnaDaRistampare idGaraLoc
    ScriviNotaSqualifica = True
    Exit Function
errore:
    GestisciErrore "modRisultatiGara.ScriviNotaSqualifica", "Gara " & idGaraLoc & ", atleta " & codAtleta
End Function

' -----------------------------------------------------------------------------
' ConfermaBatteria (02/01/2027, richiesta di Fabio)
'   Da chiamare quando si LASCIA una batteria. Se la batteria ha almeno un tempo
'   si considera svolta e si scrive l'ora della gara (OraGara) a tutti i suoi
'   atleti che non ce l'hanno:
'   - chi era "da inserire" diventa cosi' ASSENTE (vedi NOTA SULL'ASSENZA);
'   - chi ha gia' un risultato senza ora la riceve (serve al tracciato FIN).
'   L'ora e' l'ultima gia' presente nella batteria; se non ce n'e' nessuna e'
'   quella attuale. Le ore gia' scritte non si toccano.
'   Se non c'e' nessun tempo non fa niente: la batteria resta da inserire.
'   Le gare Australiana sono escluse: i loro tempi si gestiscono dalla scheda.
'   La gara NON torna da ristampare: nelle stampe "da inserire" e "assente"
'   sono uguali. I passaggi non si cancellano.
'   DBCrono fa la stessa cosa dopo il trasferimento dei tempi
'   (CaricaTempiInDBMeting.ConfermaBatterie): se cambia la regola, cambiarla
'   anche li'.
'   Restituisce quanti atleti sono passati da "da inserire" ad assente.
' -----------------------------------------------------------------------------
Public Function ConfermaBatteria(ByVal idLoc As Long, ByVal numTurno As Long, ByVal numCrono As Long) As Long
    Dim rs As Object, Batteria As String, senzaOra As String
    Dim conTempo As Long, mancanti As Long, assenti As Long, ultimaOra As Long, ora As String
    On Error GoTo errore

    ' Atleti della batteria (solo gare individuali del turno).
    Batteria = " WHERE SerieCrono = " & numCrono & " AND [IdGaraLocalità] IN (" & _
               "SELECT G.[IdgaraLocalità] FROM [GareLocalità] AS G INNER JOIN Distanze AS D ON G.IdGara = D.IdGara" & _
               " WHERE G.[IdLocalità] = " & idLoc & " AND G.Turno = " & numTurno & _
               " AND D.Staffetta = False AND Left(G.IdGara, 3) <> 'aus')"
    senzaOra = "Val(Nz(OraGara, '0')) = 0"        ' stessa regola di OraMancante

    Set rs = CurrentDb.OpenRecordset("SELECT Sum(IIf(Nz(TempoGara, 0) > 0, 1, 0)) AS ConTempo," & _
        " Sum(IIf(" & senzaOra & ", 1, 0)) AS Mancanti," & _
        " Sum(IIf(" & senzaOra & " AND EsitoGara = " & RG_ASSENTE & " AND Nz(TempoGara, 0) = 0, 1, 0)) AS Assenti," & _
        " Max(Val(Nz(OraGara, '0'))) AS UltimaOra FROM MeetingIscrizioni" & Batteria, RG_dbOpenSnapshot)
    conTempo = Nz(rs.Fields("ConTempo").Value, 0)
    mancanti = Nz(rs.Fields("Mancanti").Value, 0)
    assenti = Nz(rs.Fields("Assenti").Value, 0)
    ultimaOra = Nz(rs.Fields("UltimaOra").Value, 0)
    rs.Close
    Set rs = Nothing
    If conTempo = 0 Or mancanti = 0 Then Exit Function

    If ultimaOra > 0 Then ora = Format$(ultimaOra, "0000") Else ora = Format$(Now, "hhnn")
    CurrentDb.Execute "UPDATE MeetingIscrizioni SET OraGara = '" & ora & "'" & Batteria & _
                      " AND " & senzaOra, RG_dbFailOnError
    ConfermaBatteria = assenti
    Exit Function
errore:
    GestisciErrore "modRisultatiGara.ConfermaBatteria", "Batteria " & numCrono
End Function

' Toglie i passaggi di un atleta assente (solo i suoi: la query
' cmdCancPassaggiAssenti usata dalla scheda guarda tutta la manifestazione).
Private Sub CancellaPassaggiAtleta(ByVal idGaraLoc As Long, ByVal codAtleta As String)
    CurrentDb.Execute "DELETE FROM Passaggi WHERE " & CondizioneAtleta("", idGaraLoc, codAtleta), RG_dbFailOnError
End Sub

' La gara e' cambiata: va rielaborata prima di premiazioni e stampe
' (stesso effetto di QCmdResetRistampa).
Private Sub SegnaDaRistampare(ByVal idGaraLoc As Long)
    CurrentDb.Execute "UPDATE [GareLocalità] SET Stampato = False WHERE [IdgaraLocalità] = " & idGaraLoc, RG_dbFailOnError
End Sub


' =============================================================================
'  6) CORSIE E BATTERIE (maschera per batteria)
' =============================================================================

' Sposta un atleta in una corsia libera della stessa batteria.
Public Function ScriviCorsia(ByVal idGaraLoc As Long, ByVal codAtleta As String, ByVal nuovaCorsia As Long) As Boolean
    On Error GoTo errore
    CurrentDb.Execute "UPDATE MeetingIscrizioni SET Corsia = " & nuovaCorsia & " WHERE " & _
                      CondizioneAtleta("", idGaraLoc, codAtleta), RG_dbFailOnError
    SegnaDaRistampare idGaraLoc
    ScriviCorsia = True
    Exit Function
errore:
    GestisciErrore "modRisultatiGara.ScriviCorsia", "Gara " & idGaraLoc & ", atleta " & codAtleta
End Function

' Scambia le corsie di due atleti della stessa batteria. Le due scritture sono
' in una transazione: o riescono entrambe o non cambia niente.
Public Function ScambiaCorsie(ByRef a As RigaBatteria, ByRef b As RigaBatteria) As Boolean
    Dim ws As Object, db As Object, inTransazione As Boolean
    On Error GoTo errore
    Set ws = DBEngine.Workspaces(0)
    Set db = ws.Databases(0)
    ws.BeginTrans: inTransazione = True
    db.Execute "UPDATE MeetingIscrizioni SET Corsia = " & b.Corsia & " WHERE " & _
               CondizioneAtleta("", a.Risultato.idGaraLoc, a.Risultato.codAtleta), RG_dbFailOnError
    db.Execute "UPDATE MeetingIscrizioni SET Corsia = " & a.Corsia & " WHERE " & _
               CondizioneAtleta("", b.Risultato.idGaraLoc, b.Risultato.codAtleta), RG_dbFailOnError
    ws.CommitTrans: inTransazione = False
    SegnaDaRistampare a.Risultato.idGaraLoc
    SegnaDaRistampare b.Risultato.idGaraLoc
    ScambiaCorsie = True
    Exit Function
errore:
    ' Prima si annulla la transazione (cosi' gli archivi non restano bloccati
    ' dal messaggio), poi si segnala l'errore: Rollback non cancella Err.
    If inTransazione Then inTransazione = False: ws.Rollback
    GestisciErrore "modRisultatiGara.ScambiaCorsie"
End Function

' -----------------------------------------------------------------------------
' SpostaInBatteria
'   Sposta un atleta in un'altra batteria dello stesso turno (numero crono),
'   nella corsia indicata. La batteria di arrivo deve gia' contenere atleti
'   della STESSA gara e la corsia deve essere libera. Come nella scheda si
'   scrivono solo SerieCrono e Corsia. Negli altri casi si usa la scheda.
'   Restituisce "" se ha spostato, altrimenti il motivo.
' -----------------------------------------------------------------------------
Public Function SpostaInBatteria(ByVal idLoc As Long, ByVal numTurno As Long, ByRef riga As RigaBatteria, _
                                 ByVal nuovoCrono As Long, ByVal nuovaCorsia As Long) As String
    Dim altri(1 To RG_MAX_RIGHE) As RigaBatteria
    Dim n As Long, i As Long, stessaGara As Boolean
    On Error GoTo errore

    n = CaricaBatteria(idLoc, numTurno, nuovoCrono, altri)
    If n > RG_MAX_RIGHE Then n = RG_MAX_RIGHE
    For i = 1 To n
        If altri(i).Risultato.idGaraLoc = riga.Risultato.idGaraLoc Then stessaGara = True
        If altri(i).Corsia = nuovaCorsia Then
            SpostaInBatteria = "Nella batteria " & nuovoCrono & " la corsia " & nuovaCorsia & " e' occupata da " & altri(i).Nome & "."
            Exit Function
        End If
    Next i
    If Not stessaGara Then
        SpostaInBatteria = "Nella batteria " & nuovoCrono & " non ci sono atleti di questa gara. Per questo spostamento usare la scheda dell'atleta."
        Exit Function
    End If

    CurrentDb.Execute "UPDATE MeetingIscrizioni SET SerieCrono = " & nuovoCrono & ", Corsia = " & nuovaCorsia & " WHERE " & _
                      CondizioneAtleta("", riga.Risultato.idGaraLoc, riga.Risultato.codAtleta), RG_dbFailOnError
    SegnaDaRistampare riga.Risultato.idGaraLoc
    Exit Function
errore:
    SpostaInBatteria = "Spostamento non riuscito: " & Err.Description
    GestisciErrore "modRisultatiGara.SpostaInBatteria"
End Function

' Condizione SQL sulla chiave di MeetingIscrizioni (e di Passaggi).
' prefisso = alias della tabella con il punto, oppure "".
Private Function CondizioneAtleta(ByVal prefisso As String, ByVal idGaraLoc As Long, ByVal codAtleta As String) As String
    CondizioneAtleta = prefisso & "[IdGaraLocalità] = " & idGaraLoc & " AND " & _
                       prefisso & "CodiceAtleta = '" & Replace(codAtleta, "'", "''") & "'"
End Function
