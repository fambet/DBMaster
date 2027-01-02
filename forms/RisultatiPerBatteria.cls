Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database
Option Explicit
' =============================================================================
' RisultatiPerBatteria   (versione DBMaster, 01/01/2027; nata in DBMeeting)
'
' SCOPO
'   Inserimento dei risultati con tutta la batteria visibile, come sul
'   cartellino: una riga per corsia (al massimo 10), con tempo, esito e corsia
'   modificabili. I dettagli (piazzamento manuale, jolly, ore...) restano
'   nella scheda RisultatiConRegistrazione, che si apre da qui con il doppio
'   clic, con F2 o con il pulsante Scheda atleta.
'   I passaggi si aprono direttamente da qui (pulsante, tasto P o doppio clic
'   sulla colonna Pass.) e alla chiusura si torna qui: vedi modPassaggi.
'
' COME E' FATTA
'   - La maschera NON e' associata a una query. I controlli delle righe sono
'     fissi e numerati: Corsia1..10, Atleta1..10, Anno1..10, Soc1..10,
'     Iscr1..10, Tempo1..10, Esito1..10, Pos1..10, Pass1..10, Punti1..10,
'     Nota1..10.
'   - mRighe(n) contiene i dati dell'atleta mostrato nella riga n;
'     mPiena(n) = False se la corsia e' vuota.
'   - Ogni modifica si salva SUBITO, un atleta alla volta. Prima di scrivere si
'     rilegge l'archivio: se DBCrono o un'altra postazione hanno cambiato il
'     risultato, si chiede cosa fare.
'   - Le regole (punti, esito, rettifiche) sono in modRisultatiGara, le stesse
'     della scheda.
'   - Gli eventi delle righe sono scritti nelle proprieta' dei controlli come
'     funzioni con il numero di riga, per esempio  =RigaAttiva(3) . Solo il
'     controllo del tempo (TempoN_BeforeUpdate) ha una routine per riga,
'     perche' deve poter rifiutare il dato.
'
' TASTI (nella casella del tempo)
'   Invio, Tab, freccia giu'/su  corsia seguente / precedente
'   Pag giu' / Pag su            batteria seguente / precedente (quella lasciata, se
'                                ha almeno un tempo, si conferma: PassaABatteria)
'   A oppure -                   assente
'   S                            squalifica (apre l'elenco dei motivi)
'   R                            ritirato (squalifica di tipo T nel tracciato FIN)
'   N                            precisazione della squalifica (facoltativa, per
'                                stampe e risultati online: modNotaSqualifica)
'   V                            annulla l'esito (torna valida o da inserire)
'   C                            cambia corsia
'   P                            passaggi
'   F2                           scheda dell'atleta        F5   rilegge i dati
'   Esc                          lascia il tempo com'era
'
' Le staffette non compaiono: restano nella maschera StaffetteRisultati.
' =============================================================================

' Colori (REGOLABILI).
Private Const COL_CELLA As Long = 16777215            ' bianco
Private Const COL_ATTIVA As Long = 13434879           ' giallo chiaro: riga in uso
Private Const COL_TEMPO As Long = 16776960            ' azzurro, come nella scheda
Private Const COL_RETTIFICATO As Long = 33023         ' arancione, come nella scheda
Private Const COL_VERIFICARE As Long = 65535          ' giallo: lontano dall'iscrizione
Private Const COL_DOPPIA As Long = 8421631            ' rosso chiaro: corsia ripetuta
Private Const COL_TESTO As Long = 0                   ' nero
Private Const COL_SPENTO As Long = 8421504            ' grigio: atleta assente

Private Const NOME_SCHEDA As String = "RisultatiConRegistrazione"

Private mRighe(1 To RG_MAX_RIGHE) As RigaBatteria
Private mPiena(1 To RG_MAX_RIGHE) As Boolean
Private mCrono As Long              ' batteria mostrata (numero crono del turno)
Private mRiga As Long               ' riga in uso
Private mGiaAperta As Boolean       ' False fino alla prima attivazione
Private mCorsieModificabili As Boolean


' =============================================================================
'  APERTURA E CHIUSURA
' =============================================================================

Private Sub Form_Load()
    Dim n As Long
    On Error GoTo errore
    Me!LocalitàTxt = Forms!ImpostaLocalitàMeeting!CercaLocalità.Column(1) & " - T" & Turno()
    PreparaBarraStampa Me                     ' casella Risultati web (modAzioniRisultati)
    ' Corsia e batteria si cambiano solo se abilitate nelle impostazioni della
    ' manifestazione, oppure rispondendo Si' alla domanda di CorsieAbilitate.
    mCorsieModificabili = Nz(Forms!LocalitàDati!BatteriaInRisultati, False)
    ' Elenco degli esiti, uguale per tutte le righe. Le squalifiche hanno gli
    ' stessi codici della scheda (S + codice): l'elenco e' in modTracciatoFin.
    ' "Value List" va impostato PRIMA dei valori: senza, Access cerca una tabella
    ' con quel nome e l'elenco resta vuoto.
    For n = 1 To RG_MAX_RIGHE
        Me("Esito" & n).RowSourceType = "Value List"
        Me("Esito" & n).RowSource = ElencoEsitiBatteria()
        Me("Corsia" & n).Locked = Not mCorsieModificabili
    Next n
    AggiornaElencoBatterie
    MostraBatteria BatteriaDaCompletare(0)
uscita:
    Exit Sub
errore:
    GestisciErrore "RisultatiPerBatteria.Form_Load"
    Resume uscita
End Sub

' Al ritorno dalla scheda (o da un'altra maschera) si rileggono i dati, a meno
' che l'operatore stia scrivendo un tempo.
Private Sub Form_Activate()
    If Not mGiaAperta Then                    ' prima volta: ci ha gia' pensato Form_Load
        mGiaAperta = True
        Exit Sub
    End If
    If StaScrivendo() Then Exit Sub
    RicaricaBatteria
End Sub

Private Sub Form_Close()
    Dim origine As String
    origine = Nz(Me.OpenArgs, "")
    ' Se la maschera di partenza non c'e' piu' si torna a quella iniziale.
    If Len(origine) > 0 Then
        If Not Caricata(origine) Then origine = ""
    End If
    Call ChiudiMaschera(origine, Me.Name)
End Sub

Private Sub Esci_Click()
    DoCmd.Close acForm, Me.Name
End Sub


' =============================================================================
'  SCELTA DELLA BATTERIA
' =============================================================================

Private Function Turno() As Long
    Turno = Nz(Forms!ImpostaLocalitàMeeting!Turno, 0)
End Function

Private Function IdManifestazione() As Long
    IdManifestazione = Nz(Forms!ImpostaLocalitàMeeting!CercaLocalità, 0)
End Function

' Parte FROM ... WHERE comune: iscrizioni individuali del turno con batteria.
Private Function SqlTurno() As String
    SqlTurno = " FROM ((MeetingIscrizioni AS I INNER JOIN [GareLocalità] AS G ON I.[IdGaraLocalità] = G.[IdgaraLocalità])" & _
               " INNER JOIN Distanze AS D ON G.IdGara = D.IdGara)" & _
               " LEFT JOIN MeetingIscritti AS T ON (I.[IdLocalità] = T.[IdLocalità]) AND (I.CodiceAtleta = T.CodiceAtleta)" & _
               " WHERE G.[IdLocalità] = " & IdManifestazione() & " AND G.Turno = " & Turno() & _
               " AND D.Staffetta = False AND I.SerieCrono > 0"
End Function

' Condizione SQL "risultato ancora da inserire" (vedi NOTA SULL'ASSENZA in
' modRisultatiGara). Chi e' assente da tutto il meeting non si conta.
Private Function SqlDaInserire() As String
    SqlDaInserire = "(I.EsitoGara = " & RG_ASSENTE & " AND Nz(I.TempoGara, 0) = 0" & _
                    " AND Val(Nz(I.OraGara, '0')) = 0 AND Nz(T.Assente, False) = False)"
End Function

' Elenco a discesa delle batterie, con quanti risultati mancano.
Private Sub AggiornaElencoBatterie()
    Me!CercaBatteria.RowSource = "SELECT I.SerieCrono, First(D.Descrizione & IIf(G.Sesso = 'Z', '', ' ' & G.Sesso)) AS Gara," & _
        " Sum(IIf(" & SqlDaInserire() & ", 1, 0)) AS Mancano" & _
        SqlTurno() & " GROUP BY I.SerieCrono ORDER BY I.SerieCrono"
End Sub

' Un numero letto dall'archivio (0 se non c'e').
Private Function LeggiNumero(ByVal istruzione As String) As Long
    Dim rs As Object
    Set rs = CurrentDb.OpenRecordset(istruzione, dbOpenSnapshot)
    If Not rs.EOF Then LeggiNumero = Nz(rs.Fields(0).Value, 0)
    rs.Close
End Function

' Prima batteria con risultati mancanti (di una gara, se indicata); se sono
' tutte complete, la prima. 0 se nel turno non ci sono batterie.
Private Function BatteriaDaCompletare(ByVal idGaraLoc As Long) As Long
    Dim soloGara As String
    If idGaraLoc > 0 Then soloGara = " AND G.[IdgaraLocalità] = " & idGaraLoc
    BatteriaDaCompletare = LeggiNumero("SELECT Min(I.SerieCrono)" & SqlTurno() & soloGara & " AND " & SqlDaInserire())
    If BatteriaDaCompletare = 0 Then BatteriaDaCompletare = LeggiNumero("SELECT Min(I.SerieCrono)" & SqlTurno() & soloGara)
End Function

' -----------------------------------------------------------------------------
' Cambio di batteria (02/01/2027, richiesta di Fabio)
'   Passando ad un'altra batteria quella lasciata si conferma: se ha almeno un
'   tempo, chi e' rimasto "da inserire" diventa assente e chi non ha l'ora della
'   gara la riceve (regola in modRisultatiGara.ConfermaBatteria). In basso si
'   legge quante assenze sono state confermate; un tempo scritto dopo rende
'   comunque valida la gara. Rileggere la stessa batteria (F5, ritorno dalla
'   scheda) o chiudere la maschera non conferma niente.
' -----------------------------------------------------------------------------
Private Sub PassaABatteria(ByVal numCrono As Long)
    Dim lasciata As Long, assenze As Long
    lasciata = mCrono
    If numCrono <> lasciata Then assenze = LasciaBatteria()
    MostraBatteria numCrono
    AvvisaAssenze lasciata, assenze
End Sub

' Conferma la batteria aperta. Restituisce le assenze confermate.
Private Function LasciaBatteria() As Long
    If mCrono = 0 Then Exit Function
    LasciaBatteria = ConfermaBatteria(IdManifestazione(), Turno(), mCrono)
    If LasciaBatteria > 0 Then Me!CercaBatteria.Requery       ' quanti mancano nell'elenco
End Function

' Aggiunge all'avviso in basso le assenze confermate nella batteria lasciata.
Private Sub AvvisaAssenze(ByVal numCrono As Long, ByVal assenze As Long)
    If assenze = 0 Then Exit Sub
    Me!Avviso = Accoda(Nz(Me!Avviso, ""), "Batteria " & numCrono & ": " & _
                IIf(assenze = 1, "1 atleta senza tempo segnato assente.", assenze & " atleti senza tempo segnati assenti."))
End Sub

Private Sub CercaBatteria_AfterUpdate()
    If Nz(Me!CercaBatteria, 0) > 0 Then PassaABatteria Me!CercaBatteria
End Sub

' Scelta della gara: va alla sua prima batteria da completare.
Private Sub SelezioneGara_AfterUpdate()
    Dim crono As Long
    If Nz(Me!SelezioneGara, 0) = 0 Then Exit Sub
    crono = BatteriaDaCompletare(Me!SelezioneGara)
    If crono = 0 Then
        MsgBox "Questa gara non ha ancora le batterie.", vbInformation, "Batterie"
    Else
        PassaABatteria crono
    End If
End Sub

' Pulsante Prossima da fare: prima batteria del turno con risultati mancanti.
' Quella aperta si conferma PRIMA della ricerca, altrimenti con un assente non
' ancora segnato si tornerebbe sempre alla stessa.
Private Sub ProssimaDaFare_Click()
    Dim crono As Long, lasciata As Long, assenze As Long
    On Error GoTo errore
    lasciata = mCrono
    assenze = LasciaBatteria()
    crono = LeggiNumero("SELECT Min(I.SerieCrono)" & SqlTurno() & " AND " & SqlDaInserire())
    If crono = 0 Then
        If assenze > 0 Then RicaricaBatteria      ' mostra le assenze confermate
        Me!Avviso = "Tutte le batterie individuali del turno sono complete."
    Else
        MostraBatteria crono
    End If
    AvvisaAssenze lasciata, assenze
    Exit Sub
errore:
    GestisciErrore "RisultatiPerBatteria.ProssimaDaFare_Click"
End Sub

Private Sub Precedente_Click()
    CambiaBatteria -1
End Sub

Private Sub Successiva_Click()
    CambiaBatteria 1
End Sub

' Batteria seguente (1) o precedente (-1) fra quelle delle gare individuali:
' i numeri delle staffette si saltano. Andando avanti dall'ultima batteria non
' c'e' dove passare, ma la si conferma lo stesso: resterebbe da inserire.
Private Sub CambiaBatteria(ByVal verso As Long)
    Dim crono As Long, assenze As Long
    On Error GoTo errore
    If verso > 0 Then
        crono = LeggiNumero("SELECT Min(I.SerieCrono)" & SqlTurno() & " AND I.SerieCrono > " & mCrono)
    Else
        crono = LeggiNumero("SELECT Max(I.SerieCrono)" & SqlTurno() & " AND I.SerieCrono < " & mCrono)
    End If
    If crono = 0 Then
        Beep
        If verso > 0 Then assenze = LasciaBatteria()
        If assenze > 0 Then RicaricaBatteria
        Me!Avviso = IIf(verso > 0, "Questa e' l'ultima batteria del turno.", "Questa e' la prima batteria del turno.")
        AvvisaAssenze mCrono, assenze
    Else
        PassaABatteria crono
    End If
    Exit Sub
errore:
    GestisciErrore "RisultatiPerBatteria.CambiaBatteria"
End Sub


' =============================================================================
'  VISUALIZZAZIONE
' =============================================================================

' -----------------------------------------------------------------------------
' MostraBatteria
'   Legge la batteria e la dispone per corsia: le corsie vuote restano in
'   bianco, come sul cartellino. Il numero di corsie e' quello della gara
'   (GareLocalità.Corsie), allargato se un atleta ha una corsia piu' alta.
'   Atleti con corsia ripetuta o fuori vasca vanno in fondo, con un avviso.
' -----------------------------------------------------------------------------
Private Sub MostraBatteria(ByVal numCrono As Long)
    Dim lette(1 To RG_MAX_RIGHE) As RigaBatteria, vuota As RigaBatteria
    Dim n As Long, Totale As Long, i As Long, posto As Long, Corsie As Long, prima As Long
    Dim ultima As Long, fuoriPosto As Long, diverse As Boolean
    Dim Vasca As Long, alta As Long           ' corsie della gara, corsia piu' alta usata

    ' Il fuoco non puo' stare su un controllo che si sta per nascondere.
    On Error Resume Next
    Me!CercaBatteria.SetFocus
    On Error GoTo errore
    mCrono = numCrono
    mRiga = 0
    If numCrono > 0 Then Totale = CaricaBatteria(IdManifestazione(), Turno(), numCrono, lette)
    n = Totale
    If n > RG_MAX_RIGHE Then n = RG_MAX_RIGHE

    ' Numero di corsie da mostrare.
    For i = 1 To n
        If lette(i).CorsieVasca > Vasca Then Vasca = lette(i).CorsieVasca
        If lette(i).Corsia > alta And lette(i).Corsia <= RG_MAX_RIGHE Then alta = lette(i).Corsia
        If lette(i).DescrizioneGara <> lette(1).DescrizioneGara Then diverse = True
    Next i
    If Vasca > RG_MAX_RIGHE Then Vasca = RG_MAX_RIGHE
    Corsie = IIf(alta > Vasca, alta, Vasca)
    ' Vasche numerate da 0 (0-7, 0-9): un solo atleta in corsia 0 e nessuno
    ' nell'ultima. Altrimenti la corsia 0 vuol dire "non assegnata".
    prima = 1
    If n > 1 And alta < Vasca Then
        If lette(1).Corsia = 0 And lette(2).Corsia > 0 Then prima = 0
    End If

    For i = 1 To RG_MAX_RIGHE
        mRighe(i) = vuota: mPiena(i) = False
    Next i
    ' 1) ognuno nella riga della sua corsia
    For i = 1 To n
        posto = lette(i).Corsia - prima + 1
        If posto >= 1 And posto <= Corsie Then
            If Not mPiena(posto) Then
                mRighe(posto) = lette(i): mPiena(posto) = True
                lette(i).crono = -1               ' gia' sistemato
            End If
        End If
    Next i
    ' 2) gli altri in fondo, oppure nella prima riga libera
    ultima = Corsie
    For i = 1 To n
        If lette(i).crono <> -1 Then
            fuoriPosto = fuoriPosto + 1
            If ultima < RG_MAX_RIGHE Then
                ultima = ultima + 1: posto = ultima
            Else
                posto = 1
                Do While mPiena(posto)
                    posto = posto + 1
                Loop
            End If
            mRighe(posto) = lette(i): mPiena(posto) = True
        End If
    Next i

    For i = 1 To RG_MAX_RIGHE
        MostraRiga i, (i <= ultima), prima + i - 1, diverse
    Next i

    ' Intestazione e avvisi
    Me!CercaBatteria = IIf(numCrono > 0, numCrono, Null)
    Me!Avviso = ""
    If n = 0 Then
        Me!Titolo = ""
        Me!Avviso = "Nel turno non ci sono batterie di gare individuali."
    Else
        Me!SelezioneGara = lette(1).Risultato.idGaraLoc
        Me!Titolo = IIf(diverse, "Gare raggruppate", lette(1).DescrizioneGara & "  -  batteria " & numCrono)
        If Totale > RG_MAX_RIGHE Then
            Me!Avviso = "Atleti in batteria: " & Totale & ". Qui se ne vedono " & RG_MAX_RIGHE & ", gli altri solo dalla scheda."
        ElseIf fuoriPosto > 0 Then
            Me!Avviso = "Controllare le corsie: ce ne sono di ripetute o non assegnate."
        End If
    End If
    AggiornaConteggio
    ScegliPrimoDaInserire
    Exit Sub
errore:
    GestisciErrore "RisultatiPerBatteria.MostraBatteria", "Batteria " & numCrono
End Sub

' Rilegge la batteria aperta restando sullo stesso atleta.
Private Sub RicaricaBatteria()
    Dim IdGara As Long, cod As String
    If mRiga > 0 Then
        If mPiena(mRiga) Then IdGara = mRighe(mRiga).Risultato.idGaraLoc: cod = mRighe(mRiga).Risultato.codAtleta
    End If
    If mCrono = 0 Then
        MostraBatteria BatteriaDaCompletare(0)
    Else
        MostraBatteria mCrono
    End If
    If IdGara > 0 Then ScegliAtleta IdGara, cod
End Sub

' Mostra o nasconde una riga e la riempie. numCorsia = corsia della riga vuota.
Private Sub MostraRiga(ByVal n As Long, ByVal visibile As Boolean, ByVal numCorsia As Long, ByVal conGara As Boolean)
    Dim Nome As Variant
    For Each Nome In Array("Corsia", "Atleta", "Anno", "Soc", "Iscr", "Pos", "Pass", "Punti", "Nota")
        Me(Nome & n).Visible = visibile
        Me(Nome & n) = Null
    Next Nome
    ' Tempo ed esito solo dove c'e' un atleta: nelle corsie vuote non si scrive.
    Me("Tempo" & n).Visible = visibile And mPiena(n)
    Me("Esito" & n).Visible = visibile And mPiena(n)
    Me("Nota" & n).tag = IIf(conGara, "G", "")       ' ricorda se scrivere la gara
    If Not visibile Then Exit Sub
    If mPiena(n) Then
        RiempiRigaMaschera n
    Else
        Me("Corsia" & n) = numCorsia
        Me("Corsia" & n).Locked = True
        ColoraRiga n
    End If
End Sub

' Scrive nei controlli i dati di mRighe(n).
Private Sub RiempiRigaMaschera(ByVal n As Long)
    Dim Nota As String
    With mRighe(n)
        Me("Corsia" & n) = .Corsia
        Me("Corsia" & n).Locked = Not mCorsieModificabili
        Me("Atleta" & n) = .Nome
        Me("Anno" & n) = .anno
        Me("Soc" & n) = .NomeSocieta
        Me("Iscr" & n) = TestoTempoGara(.Risultato.SecondiIscrizione)
        Me("Tempo" & n) = TestoTempoGara(.Risultato.secondi)
        Me("Tempo" & n).Locked = .EAustraliana        ' tempi solo dalla scheda
        Me("Esito" & n).Locked = .EAustraliana
        Me("Esito" & n) = CodiceEsito(.Risultato)
        Me("Punti" & n) = IIf(.Risultato.PuntiGara > 0, .Risultato.PuntiGara, Null)

        If Me("Nota" & n).tag = "G" Then Nota = .DescrizioneGara
        If .Risultato.Esito = RG_SQUALIFICATO And Len(.NotaSqualifica) > 0 Then Nota = Accoda(Nota, .NotaSqualifica)
        If .EAustraliana Then Nota = Accoda(Nota, "tempi dalla scheda")
        If .AssenteMeeting Then Nota = Accoda(Nota, "assente dal meeting")
        If .Rettificato Then Nota = Accoda(Nota, "crono " & TestoTempoGara(.SecondiCrono))
        If TempoDaVerificare(.Risultato) Then Nota = Accoda(Nota, "verificare il tempo")
        If .Risultato.CodPrimato > 0 Then Nota = Accoda(Nota, TestoPrimato(.Risultato))
        If .FuoriGara Or Not .Risultato.InClassifica Then Nota = Accoda(Nota, "fuori gara")
        If .Risultato.PiazzamentoManuale Then Nota = Accoda(Nota, "piazz. manuale")
        Me("Nota" & n) = Nota
        Me("Nota" & n).ControlTipText = Nota
    End With
    ColoraRiga n
End Sub

Private Function Accoda(ByVal Testo As String, ByVal aggiunta As String) As String
    Accoda = Testo & IIf(Len(Testo) > 0, "; ", "") & aggiunta
End Function

' Codice dell'elenco Esito: I da inserire, V valida, A assente,
' S + codice della squalifica (S9 = ritirato).
Private Function CodiceEsito(ByRef r As RisultatoGara) As String
    If DaInserire(r) Then
        CodiceEsito = "I"
    ElseIf r.Esito = RG_SQUALIFICATO Then
        CodiceEsito = "S" & IIf(r.CodSqualifica > 0, r.CodSqualifica, 1)
    ElseIf r.Esito = RG_ASSENTE And r.secondi = 0 Then
        CodiceEsito = "A"
    Else
        CodiceEsito = "V"
    End If
End Function

' Colori della riga: in uso, assente, tempo rettificato o da verificare.
Private Sub ColoraRiga(ByVal n As Long)
    Dim Nome As Variant, fondo As Long, Testo As Long, i As Long, doppia As Boolean
    fondo = IIf(n = mRiga, COL_ATTIVA, COL_CELLA)
    Testo = COL_TESTO
    If mPiena(n) Then
        If mRighe(n).AssenteMeeting Or CodiceEsito(mRighe(n).Risultato) = "A" Then Testo = COL_SPENTO
        For i = 1 To RG_MAX_RIGHE
            If i <> n And mPiena(i) And mRighe(i).Corsia = mRighe(n).Corsia Then doppia = True
        Next i
    End If
    For Each Nome In Array("Corsia", "Atleta", "Anno", "Soc", "Iscr", "Esito", "Pos", "Pass", "Punti", "Nota")
        Me(Nome & n).BackColor = fondo
        Me(Nome & n).ForeColor = Testo
    Next Nome
    If doppia Then Me("Corsia" & n).BackColor = COL_DOPPIA
    If Not mPiena(n) Then Exit Sub
    If mRighe(n).Rettificato Then
        Me("Tempo" & n).BackColor = COL_RETTIFICATO
    ElseIf TempoDaVerificare(mRighe(n).Risultato) Then
        Me("Tempo" & n).BackColor = COL_VERIFICARE
    Else
        Me("Tempo" & n).BackColor = COL_TEMPO
    End If
End Sub

Private Sub AggiornaConteggio()
    ' Chiamata dopo ogni lettura o salvataggio: un tempo nuovo puo' cambiare la
    ' posizione di tutti, un'assenza toglie i passaggi.
    AggiornaPosizioni
    AggiornaPassaggi
    ContaMancanti
End Sub

' Posizione IN BATTERIA (non la classifica della gara), dai soli tempi validi.
' Nelle batterie con gare raggruppate si conta dentro la stessa gara.
Private Sub AggiornaPosizioni()
    Dim n As Long, i As Long, posto As Long
    For n = 1 To RG_MAX_RIGHE
        posto = 0
        If ConTempoValido(n) Then
            posto = 1
            For i = 1 To RG_MAX_RIGHE
                If i <> n And ConTempoValido(i) Then
                    If mRighe(i).Risultato.idGaraLoc = mRighe(n).Risultato.idGaraLoc And _
                       mRighe(i).Risultato.secondi < mRighe(n).Risultato.secondi - 0.005 Then posto = posto + 1
                End If
            Next i
        End If
        Me("Pos" & n) = IIf(posto > 0, posto, Null)
    Next n
End Sub

Private Function ConTempoValido(ByVal n As Long) As Boolean
    If Not mPiena(n) Then Exit Function
    ConTempoValido = (mRighe(n).Risultato.Esito = RG_VALIDA And mRighe(n).Risultato.secondi > 0)
End Function

' Numero di passaggi gia' inseriti per ogni atleta (colonna Pass.), con una
' sola lettura per tutta la batteria. Vuoto = nessun passaggio.
Private Sub AggiornaPassaggi()
    Dim rs As Object, n As Long, Gare As String
    On Error GoTo errore
    For n = 1 To RG_MAX_RIGHE
        Me("Pass" & n) = Null
        If mPiena(n) Then Gare = Gare & IIf(Len(Gare) > 0, ",", "") & mRighe(n).Risultato.idGaraLoc
    Next n
    If Len(Gare) = 0 Then Exit Sub
    Set rs = CurrentDb.OpenRecordset("SELECT P.[IdGaraLocalità] AS GaraLoc, P.CodiceAtleta, Count(*) AS Quanti" & _
        " FROM Passaggi AS P INNER JOIN MeetingIscrizioni AS I" & _
        " ON (P.[IdGaraLocalità] = I.[IdGaraLocalità]) AND (P.CodiceAtleta = I.CodiceAtleta)" & _
        " WHERE I.SerieCrono = " & mCrono & " AND I.[IdGaraLocalità] IN (" & Gare & ")" & _
        " GROUP BY P.[IdGaraLocalità], P.CodiceAtleta", dbOpenSnapshot)
    Do While Not rs.EOF
        For n = 1 To RG_MAX_RIGHE
            If mPiena(n) Then
                If mRighe(n).Risultato.idGaraLoc = rs.Fields("GaraLoc").Value And _
                   mRighe(n).Risultato.codAtleta = rs.Fields("CodiceAtleta").Value Then Me("Pass" & n) = rs.Fields("Quanti").Value
            End If
        Next n
        rs.MoveNext
    Loop
    rs.Close
    Exit Sub
errore:
    GestisciErrore "RisultatiPerBatteria.AggiornaPassaggi", "Batteria " & mCrono
End Sub

' Scritta in alto a destra: quanti risultati mancano nella batteria.
Private Sub ContaMancanti()
    Dim i As Long, atleti As Long, mancano As Long
    For i = 1 To RG_MAX_RIGHE
        If mPiena(i) Then
            atleti = atleti + 1
            If DaInserire(mRighe(i).Risultato) And Not mRighe(i).AssenteMeeting Then mancano = mancano + 1
        End If
    Next i
    If atleti = 0 Then
        Me!Conteggio = ""
    ElseIf mancano = 0 Then
        Me!Conteggio = "Batteria completa"
    Else
        Me!Conteggio = "Da inserire: " & mancano & " di " & atleti
    End If
End Sub


' =============================================================================
'  SPOSTAMENTI FRA LE RIGHE
' =============================================================================

' Chiamata quando una casella della riga riceve il fuoco (proprieta'
' Su attivato dei controlli): segna la riga in uso.
Public Function RigaAttiva(ByVal n As Long)
    Dim prima As Long
    If n = mRiga Then Exit Function
    If Not mPiena(n) Then Exit Function       ' corsia vuota: resta l'atleta di prima
    prima = mRiga
    mRiga = n
    If prima > 0 Then ColoraRiga prima
    ColoraRiga n
End Function

' Porta il fuoco sul tempo della riga n. Se il tempo che si sta lasciando non e'
' valido Access rifiuta lo spostamento (errore) e si resta dov'era.
Private Function VaiAlTempo(ByVal n As Long) As Boolean
    On Error GoTo rifiutato
    Me("Tempo" & n).SetFocus
    Me("Tempo" & n).SelStart = 0
    Me("Tempo" & n).SelLength = Len(Me("Tempo" & n).Text)
    VaiAlTempo = True
rifiutato:
End Function

' Riga occupata successiva (1) o precedente (-1). Dopo l'ultima si torna alla
' prima corsia rimasta senza risultato; se non ne mancano il fuoco va sul
' pulsante della batteria seguente: un altro Invio la apre.
Private Sub Scorri(ByVal verso As Long)
    Dim n As Long
    n = mRiga + verso
    Do While n >= 1 And n <= RG_MAX_RIGHE
        If mPiena(n) Then
            VaiAlTempo n
            Exit Sub
        End If
        n = n + verso
    Loop
    If verso > 0 Then
        For n = 1 To RG_MAX_RIGHE
            If n <> mRiga And mPiena(n) Then
                If DaInserire(mRighe(n).Risultato) And Not mRighe(n).AssenteMeeting Then
                    If VaiAlTempo(n) Then Me!Avviso = "Manca il risultato della corsia " & mRighe(n).Corsia & "."
                    Exit Sub
                End If
            End If
        Next n
        On Error Resume Next                  ' tempo non valido: si resta qui
        Me!Successiva.SetFocus
    End If
End Sub

' Mette in uso il primo atleta da inserire; se sono tutti a posto, il primo.
Private Sub ScegliPrimoDaInserire()
    Dim i As Long, primo As Long
    For i = RG_MAX_RIGHE To 1 Step -1
        If mPiena(i) Then primo = i
    Next i
    For i = RG_MAX_RIGHE To 1 Step -1
        If mPiena(i) Then
            If DaInserire(mRighe(i).Risultato) And Not mRighe(i).AssenteMeeting Then primo = i
        End If
    Next i
    If primo > 0 Then
        RigaAttiva primo
        VaiAlTempo primo
    End If
End Sub

Private Sub ScegliAtleta(ByVal idGaraLoc As Long, ByVal codAtleta As String)
    Dim i As Long
    For i = 1 To RG_MAX_RIGHE
        If mPiena(i) Then
            If mRighe(i).Risultato.idGaraLoc = idGaraLoc And mRighe(i).Risultato.codAtleta = codAtleta Then
                RigaAttiva i
                VaiAlTempo i
                Exit Sub
            End If
        End If
    Next i
End Sub

' True se c'e' un testo scritto e non ancora confermato.
Private Function StaScrivendo() As Boolean
    On Error Resume Next
    StaScrivendo = (Me.ActiveControl.Text <> Nz(Me.ActiveControl.Value, ""))
    If Err.Number <> 0 Then StaScrivendo = False  ' pulsante: non ha testo
End Function

' Nome del controllo in uso senza il numero ("Tempo3" -> "Tempo").
Private Function TipoControllo() As String
    Dim Nome As String
    On Error Resume Next
    Nome = Me.ActiveControl.Name
    Do While Len(Nome) > 0 And IsNumeric(Right$(Nome, 1))
        Nome = Left$(Nome, Len(Nome) - 1)
    Loop
    TipoControllo = Nome
End Function

' -----------------------------------------------------------------------------
' Tastiera (proprieta' Anteprima tasti della maschera = Si'). KeyCode = 0
' significa "tasto gia' gestito, non passarlo alla casella".
' -----------------------------------------------------------------------------
Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
    Dim Tipo As String
    If (Shift And (acCtrlMask Or acAltMask)) <> 0 Then Exit Sub
    Tipo = TipoControllo()

    ' Tasti validi ovunque. Si sposta prima il fuoco, cosi' il tempo appena
    ' scritto viene salvato; se non e' valido non si cambia batteria.
    Select Case KeyCode
        Case vbKeyPageDown, vbKeyPageUp
            If Tipo = "Esito" Or Tipo = "SelezioneGara" Then Exit Sub  ' elenchi aperti
            If ConfermaScritto() Then CambiaBatteria IIf(KeyCode = vbKeyPageDown, 1, -1)
            KeyCode = 0
            Exit Sub
        Case vbKeyF2
            KeyCode = 0
            If ConfermaScritto() Then ApriScheda
            Exit Sub
        Case vbKeyF5
            KeyCode = 0
            If ConfermaScritto() Then RicaricaBatteria
            Exit Sub
    End Select

    ' Corsia: Invio conferma e torna sul tempo.
    If Tipo = "Corsia" And KeyCode = vbKeyReturn Then
        KeyCode = 0
        If mRiga > 0 Then VaiAlTempo mRiga
        Exit Sub
    End If
    If Tipo <> "Tempo" Or mRiga = 0 Then Exit Sub

    Select Case KeyCode
        Case vbKeyReturn, vbKeyDown
            KeyCode = 0
            Scorri 1
        Case vbKeyUp
            KeyCode = 0
            Scorri -1
        Case vbKeyTab
            KeyCode = 0
            Scorri IIf((Shift And acShiftMask) <> 0, -1, 1)
        Case vbKeyA, vbKeySubtract, 189       ' 189 = meno della tastiera normale
            KeyCode = 0
            ApplicaEsito mRiga, "A"
        Case vbKeyR
            KeyCode = 0
            ApplicaEsito mRiga, "S" & SQ_RITIRATO
        Case vbKeyV
            KeyCode = 0
            ApplicaEsito mRiga, IIf(mRighe(mRiga).Risultato.secondi > 0, "V", "I")
        Case vbKeyS
            KeyCode = 0
            If ConfermaScritto() Then
                Me("Esito" & mRiga).SetFocus
                Me("Esito" & mRiga).Dropdown
            End If
        Case vbKeyC
            KeyCode = 0
            If ConfermaScritto() Then
                If Not CorsieAbilitate() Then
                    VaiAlTempo mRiga
                    Exit Sub
                End If
                Me("Corsia" & mRiga).SetFocus
            End If
        Case vbKeyP
            KeyCode = 0
            ApriPassaggiRiga
        Case vbKeyN
            KeyCode = 0
            PrecisaSqualifica
    End Select
End Sub

' Salva il tempo che si sta scrivendo spostando il fuoco. False se il tempo
' non e' valido: il fuoco resta li'.
Private Function ConfermaScritto() As Boolean
    On Error GoTo rifiutato
    Me!Successiva.SetFocus
    ConfermaScritto = True
rifiutato:
End Function


' =============================================================================
'  TEMPO
' =============================================================================

' Una routine per riga: Access permette di rifiutare il dato (Cancel) solo cosi'.
Private Sub Tempo1_BeforeUpdate(Cancel As Integer): Cancel = TempoRifiutato(1): End Sub
Private Sub Tempo2_BeforeUpdate(Cancel As Integer): Cancel = TempoRifiutato(2): End Sub
Private Sub Tempo3_BeforeUpdate(Cancel As Integer): Cancel = TempoRifiutato(3): End Sub
Private Sub Tempo4_BeforeUpdate(Cancel As Integer): Cancel = TempoRifiutato(4): End Sub
Private Sub Tempo5_BeforeUpdate(Cancel As Integer): Cancel = TempoRifiutato(5): End Sub
Private Sub Tempo6_BeforeUpdate(Cancel As Integer): Cancel = TempoRifiutato(6): End Sub
Private Sub Tempo7_BeforeUpdate(Cancel As Integer): Cancel = TempoRifiutato(7): End Sub
Private Sub Tempo8_BeforeUpdate(Cancel As Integer): Cancel = TempoRifiutato(8): End Sub
Private Sub Tempo9_BeforeUpdate(Cancel As Integer): Cancel = TempoRifiutato(9): End Sub
Private Sub Tempo10_BeforeUpdate(Cancel As Integer): Cancel = TempoRifiutato(10): End Sub

' True (con messaggio) se il testo scritto non e' un tempo.
Private Function TempoRifiutato(ByVal n As Long) As Boolean
    Dim o As Long, m As Long, s As Long, c As Long, motivo As String
    If InterpretaTempo(Nz(Me("Tempo" & n).Value, ""), o, m, s, c, motivo) Then Exit Function
    Beep
    MsgBox motivo & vbCrLf & vbCrLf & "Esempi: 3450 = 34,50    11315 = 1:13,15", vbExclamation, "Tempo non valido"
    TempoRifiutato = True
End Function

' Dopo l'aggiornamento della casella del tempo: salva.
Public Function TempoScritto(ByVal n As Long)
    Dim o As Long, m As Long, s As Long, c As Long, motivo As String
    Dim r As RisultatoGara, prima As Double
    On Error GoTo errore
    If Not mPiena(n) Then Exit Function
    If Not InterpretaTempo(Nz(Me("Tempo" & n).Value, ""), o, m, s, c, motivo) Then GoTo uscita
    If Not DatiAggiornati(n) Then GoTo uscita

    r = mRighe(n).Risultato
    prima = r.secondi
    ImpostaTempo r, o, m, s, c
    If r.secondi = 0 And prima = 0 Then GoTo uscita                  ' niente da togliere
    If Abs(r.secondi - prima) < 0.005 Then GoTo uscita               ' stesso tempo
    If r.secondi = 0 Then
        If Not ConfermaTogliTempo(n) Then GoTo uscita
    End If
    Registra n, r, prima
    If TempoDaVerificare(mRighe(n).Risultato) Then Beep              ' casella gialla
uscita:
    RiempiRigaMaschera n
    Exit Function
errore:
    GestisciErrore "RisultatiPerBatteria.TempoScritto"
    Resume uscita
End Function

Private Function ConfermaTogliTempo(ByVal n As Long) As Boolean
    ConfermaTogliTempo = (MsgBox("Togliere il tempo " & TestoTempoGara(mRighe(n).Risultato.secondi) & " di " & mRighe(n).Nome & "?", _
                                 vbExclamation + vbYesNo + vbDefaultButton2, "Cancellazione tempo gara") = vbYes)
End Function


' =============================================================================
'  ESITO
' =============================================================================

' Scelta dall'elenco Esito della riga.
Public Function EsitoScelto(ByVal n As Long)
    ApplicaEsito n, Nz(Me("Esito" & n).Value, "")
    If mPiena(n) Then VaiAlTempo n
End Function

' codice = I, V, A, R, S1..S6 (vedi CodiceEsito).
Private Sub ApplicaEsito(ByVal n As Long, ByVal Codice As String)
    Dim r As RisultatoGara, prima As Double
    On Error GoTo errore
    If n = 0 Then Exit Sub
    If Not mPiena(n) Then Exit Sub
    If mRighe(n).EAustraliana Then
        Me!Avviso = "Per le gare Australiana usare la scheda dell'atleta (F2)."
        GoTo uscita
    End If
    If Not DatiAggiornati(n) Then GoTo uscita
    r = mRighe(n).Risultato
    prima = r.secondi
    If Codice = "" Or Codice = CodiceEsito(r) Then GoTo uscita       ' niente di nuovo

    Select Case Left$(Codice, 1)
        Case "I": AnnullaRisultato r
        Case "A": ImpostaEsito r, RG_ASSENTE
        Case "S": ImpostaEsito r, RG_SQUALIFICATO, Val(mID$(Codice, 2))
        Case "V"
            If prima = 0 Then
                Beep
                Me!Avviso = "Per una gara valida scrivere il tempo."
                GoTo uscita
            End If
            ImpostaEsito r, RG_VALIDA
    End Select
    If prima > 0 And r.secondi = 0 Then
        If Not ConfermaTogliTempo(n) Then GoTo uscita
    End If
    Registra n, r, prima
uscita:
    RiempiRigaMaschera n
    Exit Sub
errore:
    GestisciErrore "RisultatiPerBatteria.ApplicaEsito"
    Resume uscita
End Sub


' -----------------------------------------------------------------------------
' PrecisaSqualifica (tasto N, 02/01/2027)
'   Testo facoltativo accanto alla descrizione della squalifica dell'atleta in
'   uso. Si salva subito, come tutto il resto, e si vede nella colonna Nota.
' -----------------------------------------------------------------------------
Private Sub PrecisaSqualifica()
    Dim Testo As String
    On Error GoTo errore
    If Not AtletaScelto() Then Exit Sub
    If Not ConfermaScritto() Then Exit Sub        ' prima si salva il tempo appena scritto
    If Not DatiAggiornati(mRiga) Then GoTo uscita
    If mRighe(mRiga).Risultato.Esito <> RG_SQUALIFICATO Then
        Beep
        Me!Avviso = "La precisazione si scrive solo per un atleta squalificato: indicare prima la squalifica (S)."
        GoTo uscita
    End If
    With mRighe(mRiga)
        Testo = .NotaSqualifica
        If ChiediNotaSqualifica(.Nome, .DescrizioneGara, .Risultato.CodSqualifica, .Risultato.CodGara, Testo) Then
            If ScriviNotaSqualifica(.Risultato.idGaraLoc, .Risultato.codAtleta, Testo) Then .NotaSqualifica = Testo
            Me!Avviso = ""
        End If
    End With
uscita:
    RiempiRigaMaschera mRiga
    VaiAlTempo mRiga
    Exit Sub
errore:
    GestisciErrore "RisultatiPerBatteria.PrecisaSqualifica"
    Resume uscita
End Sub


' =============================================================================
'  SALVATAGGIO
' =============================================================================

' -----------------------------------------------------------------------------
' DatiAggiornati
'   Rilegge l'atleta prima di modificarlo. Se nel frattempo e' cambiato
'   (DBCrono, altra postazione) mostra il valore nuovo e chiede se proseguire.
' -----------------------------------------------------------------------------
Private Function DatiAggiornati(ByVal n As Long) As Boolean
    Dim adesso As RigaBatteria, cambiata As Boolean
    If Not RileggiRiga(mRighe(n).Risultato.idGaraLoc, mRighe(n).Risultato.codAtleta, adesso) Then
        MsgBox "L'iscrizione di " & mRighe(n).Nome & " non e' piu' presente. Premere F5 per rileggere la batteria.", vbExclamation, "Dati cambiati"
        Exit Function
    End If
    cambiata = RigaCambiata(mRighe(n), adesso)
    mRighe(n) = adesso
    DatiAggiornati = True
    If Not cambiata Then Exit Function
    DatiAggiornati = (MsgBox("Nel frattempo i dati di " & adesso.Nome & " sono cambiati in archivio:" & vbCrLf & vbCrLf & _
        "tempo " & IIf(adesso.Risultato.secondi > 0, TestoTempoGara(adesso.Risultato.secondi), "assente") & _
        ", esito " & DescrizioneEsito(CodiceEsito(adesso.Risultato)) & ", batteria " & adesso.crono & ", corsia " & adesso.Corsia & vbCrLf & vbCrLf & _
        "Scrivere comunque la modifica appena fatta?", vbQuestion + vbYesNo + vbDefaultButton2, "Dati cambiati") = vbYes)
End Function

Private Function DescrizioneEsito(ByVal Codice As String) As String
    Select Case Left$(Codice, 1)
        Case "I": DescrizioneEsito = "da inserire"
        Case "V": DescrizioneEsito = "valida"
        Case "A": DescrizioneEsito = "assente"
        Case "S": DescrizioneEsito = IIf(Val(mID$(Codice, 2)) = SQ_RITIRATO, "ritirato", "squalificato")
    End Select
End Function

' Calcola, scrive e rilegge la riga cosi' com'e' in archivio.
Private Sub Registra(ByVal n As Long, ByRef r As RisultatoGara, ByVal prima As Double)
    CalcolaRisultato r
    If Not SalvaRisultato(r, prima) Then Exit Sub
    RileggiRiga r.idGaraLoc, r.codAtleta, mRighe(n)
    Me!Avviso = ""
    AggiornaConteggio
    Me!CercaBatteria.Requery                  ' quanti mancano nell'elenco
End Sub


' =============================================================================
'  CORSIA E BATTERIA
' =============================================================================

' True se corsia e batteria si possono cambiare. Se l'impostazione della
' manifestazione e' spenta lo chiede qui, invece di mandare l'operatore nelle
' impostazioni: il si' vale solo finche' questa maschera resta aperta (come la
' casella Ab.Crono della scheda) e non cambia l'impostazione.
Private Function CorsieAbilitate() As Boolean
    Dim n As Long
    If Not mCorsieModificabili Then
        If MsgBox("Il cambio di corsia e batteria e' disattivato, per evitare modifiche involontarie." & vbCrLf & vbCrLf & _
                  "Abilitarlo finche' questa maschera resta aperta?", vbQuestion + vbYesNo, "Cambio corsia e batteria") = vbYes Then
            mCorsieModificabili = True
            For n = 1 To RG_MAX_RIGHE
                If mPiena(n) Then Me("Corsia" & n).Locked = False
            Next n
        End If
    End If
    CorsieAbilitate = mCorsieModificabili
End Function

' Nuova corsia scritta nella riga n. Se e' occupata propone lo scambio.
Public Function CorsiaCambiata(ByVal n As Long)
    Dim nuova As Long, i As Long, altro As Long
    Dim altroDati As RigaBatteria, fatto As Boolean, scritto As String
    On Error GoTo errore
    If Not mPiena(n) Then Exit Function
    scritto = Trim$(Nz(Me("Corsia" & n).Value, ""))
    If Not (scritto Like "#" Or scritto Like "##") Then GoTo nonValida
    nuova = CLng(scritto)
    If nuova > RG_MAX_RIGHE Then GoTo nonValida
    If nuova = mRighe(n).Corsia Then GoTo uscita
    If Not DatiAggiornati(n) Then GoTo uscita

    For i = 1 To RG_MAX_RIGHE
        If i <> n And mPiena(i) And mRighe(i).Corsia = nuova Then altro = i
    Next i
    If altro = 0 Then
        fatto = ScriviCorsia(mRighe(n).Risultato.idGaraLoc, mRighe(n).Risultato.codAtleta, nuova)
    Else
        ' L'altro atleta deve essere ancora in quella corsia.
        If RileggiRiga(mRighe(altro).Risultato.idGaraLoc, mRighe(altro).Risultato.codAtleta, altroDati) Then
            If altroDati.Corsia <> nuova Or altroDati.crono <> mCrono Then
                MsgBox "Le corsie sono cambiate in archivio: la batteria viene riletta.", vbInformation, "Dati cambiati"
                fatto = True                  ' solo rilettura
            ElseIf MsgBox("La corsia " & nuova & " e' di " & altroDati.Nome & "." & vbCrLf & vbCrLf & _
                          "Scambiare le corsie dei due atleti?", vbQuestion + vbYesNo, "Cambio corsia") = vbYes Then
                fatto = ScambiaCorsie(mRighe(n), altroDati)
            End If
        End If
    End If
    If fatto Then
        mRiga = n
        RicaricaBatteria
        Exit Function
    End If
uscita:
    RiempiRigaMaschera n
    Exit Function
nonValida:
    Beep
    Me!Avviso = "Corsia non valida: scrivere un numero fino a " & RG_MAX_RIGHE & "."
    GoTo uscita
errore:
    GestisciErrore "RisultatiPerBatteria.CorsiaCambiata"
    Resume uscita
End Function

' Sposta l'atleta in uso in un'altra batteria della stessa gara.
Private Sub SpostaBatteria_Click()
    Dim risposta As String, crono As Long, motivo As String
    On Error GoTo errore
    If Not AtletaScelto() Then Exit Sub
    If Not CorsieAbilitate() Then Exit Sub
    If Not DatiAggiornati(mRiga) Then RiempiRigaMaschera mRiga: Exit Sub
    risposta = Trim$(InputBox("Spostare " & mRighe(mRiga).Nome & " in quale batteria?" & vbCrLf & _
                              "(numero crono del turno, quello dell'elenco in alto)", "Cambio batteria"))
    If risposta = "" Then Exit Sub
    If Not IsNumeric(risposta) Or Len(risposta) > 4 Then MsgBox "Numero di batteria non valido.", vbExclamation, "Cambio batteria": Exit Sub
    crono = CLng(risposta)
    If crono = mCrono Then Exit Sub
    risposta = Trim$(InputBox("In quale corsia della batteria " & crono & "?", "Cambio batteria", mRighe(mRiga).Corsia))
    If risposta = "" Then Exit Sub
    If Not (risposta Like "#" Or risposta = "10") Then MsgBox "Corsia non valida.", vbExclamation, "Cambio batteria": Exit Sub
    motivo = SpostaInBatteria(IdManifestazione(), Turno(), mRighe(mRiga), crono, CLng(risposta))
    If motivo <> "" Then
        MsgBox motivo, vbExclamation, "Cambio batteria"
        Exit Sub
    End If
    AggiornaElencoBatterie
    MostraBatteria mCrono
    Me!Avviso = "Atleta spostato nella batteria " & crono & "."
    Exit Sub
errore:
    GestisciErrore "RisultatiPerBatteria.SpostaBatteria_Click"
End Sub


' =============================================================================
'  PASSAGGI, SCHEDA, STAMPE (scheda e stampe usano RisultatiConRegistrazione)
' =============================================================================

Private Function AtletaScelto() As Boolean
    If mRiga > 0 Then AtletaScelto = mPiena(mRiga)
    If Not AtletaScelto Then Beep: Me!Avviso = "Scegliere prima un atleta."
End Function

' Doppio clic su una riga.
Public Function SchedaDaRiga(ByVal n As Long)
    If Not mPiena(n) Then Exit Function
    RigaAttiva n
    ApriScheda
End Function

Private Sub Scheda_Click()
    ApriScheda
End Sub

Private Sub Passaggi_Click()
    ApriPassaggiRiga
End Sub

' Doppio clic sulla colonna Pass. (numero dei passaggi) di una riga.
Public Function PassaggiDaRiga(ByVal n As Long)
    If Not mPiena(n) Then Exit Function
    RigaAttiva n
    ApriPassaggiRiga
End Function

' Apre i passaggi dell'atleta in uso SENZA passare dalla scheda. Alla chiusura
' si torna qui: Form_Activate rilegge la batteria e resta sullo stesso atleta.
Private Sub ApriPassaggiRiga()
    On Error GoTo errore
    If Not AtletaScelto() Then Exit Sub
    If Not ConfermaScritto() Then Exit Sub        ' prima si salva il tempo appena scritto
    With mRighe(mRiga)
        ApriPassaggi .Risultato.idGaraLoc, .Risultato.codAtleta, .Registrazione, .Nome, .DescrizioneGara, Me.Name
    End With
    Exit Sub
errore:
    GestisciErrore "RisultatiPerBatteria.ApriPassaggiRiga"
End Sub

' Apre la scheda sull'atleta in uso e nasconde questa maschera: alla chiusura
' della scheda si torna qui (ChiudiMaschera). True se la scheda e' aperta.
Private Function ApriScheda() As Boolean
    On Error GoTo errore
    If Not AtletaScelto() Then Exit Function
    If Not ConfermaScritto() Then Exit Function   ' prima si salva il tempo appena scritto
    Me.Visible = False
    DoCmd.OpenForm NOME_SCHEDA, , , , , , Me.Name
    If Not Forms(NOME_SCHEDA).MostraAtleta(mRighe(mRiga).Risultato.idGaraLoc, mRighe(mRiga).Risultato.codAtleta, Me.Name) Then
        MsgBox "La scheda non trova l'atleta: controllare anno di nascita e categoria.", vbExclamation, "Scheda atleta"
        Exit Function
    End If
    ApriScheda = True
    Exit Function
errore:
    GestisciErrore "RisultatiPerBatteria.ApriScheda"
    Me.Visible = True
End Function

' Stampa e premiazioni riguardano la GARA dell'atleta in uso e sono quelle
' della scheda (modAzioniRisultati), che resta aperta sotto l'anteprima.
Private Sub Stampa_Click()
    Dim web As Variant
    web = Me!risultatiWeb
    If ApriScheda() Then
        Forms(NOME_SCHEDA)!risultatiWeb = web
        AzioneStampaIndividuale Forms(NOME_SCHEDA)
    End If
End Sub

Private Sub StampaPremiazioni_Click()
    Dim web As Variant
    web = Me!risultatiWeb
    If ApriScheda() Then
        Forms(NOME_SCHEDA)!risultatiWeb = web
        AzionePremiazioniIndividuale Forms(NOME_SCHEDA)
    End If
End Sub

' Pubblica come provvisorie le batterie gia' disputate della gara dell'atleta
' in uso.
Private Sub BatterieOnline_Click()
    On Error GoTo errore
    If Not AtletaScelto() Then Exit Sub
    Call PubblicaBatterieProvvisorie(mRighe(mRiga).Risultato.idGaraLoc)
    Exit Sub
errore:
    GestisciErrore "RisultatiPerBatteria.BatterieOnline_Click"
End Sub
