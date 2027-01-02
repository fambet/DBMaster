Attribute VB_Name = "modClassificheCombinate"
Option Compare Database
Option Explicit
' =============================================================================
' modClassificheCombinate  (DBMaster, 26/12/2026)
'
' CLASSIFICHE COMBINATE A PUNTI: premiazioni aggiuntive date dalla somma dei
' punti tabellari di due o piu' gare della stessa manifestazione.
' Da non confondere con la "Combinata" gia' esistente (Nuoto.Combinata), che
' somma i TEMPI con le penalita' e non e' stata toccata.
'
' REGOLE (decise da Fabio il 26/12/2026)
'   - fino a 5 definizioni per manifestazione, ognuna comune ai due sessi
'     (due classifiche: femmine e maschi) oppure solo femmine / solo maschi;
'   - entrano solo gli atleti master, non fuori gara, che hanno un risultato
'     valido con punti tabellari in TUTTE le gare della definizione;
'   - classifica assoluta (senza divisione per categoria), per punti decrescenti;
'   - a parita' di totale viene prima chi ha il miglior punteggio singolo; se
'     anche quello e' uguale gli atleti hanno la stessa posizione;
'   - si stampano e si pubblicano solo i primi N (AtletiDaStampare, 3 se non si
'     cambia). Un pari merito sull'ultima posizione utile entra per intero.
'
' DOVE STANNO I DATI (backend, tabelle create da Utility.CreaClassificheCombinate)
'   ClassificheCombinate      IdLocalità + Numero (1-5), Descrizione,
'                             Sesso (E = entrambi, F, M), AtletiDaStampare,
'                             Pubblicata (Si' = compare online)
'   ClassificheCombinateGare  IdLocalità + Numero + IdGara: le gare da sommare
'   La classifica NON si salva: si ricalcola ogni volta dai risultati, quindi
'   una correzione a un risultato vale subito per anteprima e PDF; per la
'   pagina online bisogna aggiornare la pubblicazione.
'
' COME SI USA IL MODULO
'   1. ClCombCalcola(manifestazione, numero) legge definizione e risultati e
'      tiene in memoria la classifica (variabili mXxx qui sotto);
'   2. chi deve mostrarla la legge con le altre funzioni:
'      - report StampaClassificaCombinata: ClCombPosizione, ClCombTotale, ...
'        (per codice atleta, usate nella query e nelle caselle del report);
'      - pagine online: ClCombQuanti e ClCombCampo (per sesso e numero di riga).
'
' ONLINE: Nuoto.CreaIndiceGare chiama ClCombPubblicaOnline. Se la nuova
' pubblicazione e' accesa scrive il file cl_combinataN.js (modPubblicazioneWeb),
' altrimenti la pagina classica <localita'>_combinataN.htm. Il PDF non va online.
'
' Solo late binding. Errori: modErrori.GestisciErrore / RegistraEvento.
' =============================================================================

' Numero massimo di definizioni per manifestazione. Se si cambia, cambiare
' anche la regola di validita' in Utility.CreaClassificheCombinate.
Public Const CLCOMB_MAX As Integer = 5
' Numero minimo di gare perche' la definizione sia una combinata.
Public Const CLCOMB_MIN_GARE As Integer = 2
Private Const NOME_REPORT As String = "StampaClassificaCombinata"
Private Const TITOLO_MSG As String = "Classifiche combinate a punti"

' Un atleta della classifica. Punti e Tempi hanno una posizione per ogni gara
' della definizione (1..mNumGare, stesso ordine di mGare).
Private Type RigaClComb
    Codice As String
    Atleta As String
    Sesso As String
    anno As String
    Categoria As String
    Societa As String
    Punti() As Currency
    Tempi() As String
    Totale As Currency
    Migliore As Currency
    Posizione As Long
End Type

' ---- classifica calcolata per ultima da ClCombCalcola
Private mDescrizione As String
Private mManifestazione As String
Private mNumGare As Integer
Private mGare() As String              ' codici gara (1..mNumGare), es. 100MX
Private mNomiGare() As String          ' descrizioni, es. 100 Misti
Private mRighe() As RigaClComb         ' SOLO gli atleti selezionati, in ordine
Private mQuante As Long                ' quante righe ci sono in mRighe
Private mIndice As Object              ' dizionario CodiceAtleta -> posizione in mRighe


' =============================================================================
'  CALCOLO
' =============================================================================

' Calcola la classifica della definizione "Numero" della manifestazione e la
' tiene in memoria. Restituisce False, con la spiegazione in "motivo", se la
' definizione non esiste o ha meno di due gare. Una classifica senza atleti
' non e' un errore: restituisce True e ClCombQuanti vale 0.
Public Function ClCombCalcola(ByVal idLoc As Long, ByVal Numero As Integer, _
                              Optional ByRef motivo As String = "") As Boolean
    Dim db As Object, rs As Object
    Dim sessi As String, limite As Long
    Dim Tutte() As RigaClComb, nTutte As Long
    Dim posGara As Object                  ' codice gara -> posizione in mGare
    Dim indici As Object                   ' codice atleta -> posizione in tutte()
    Dim Codice As String, g As Integer, r As Long
    Dim valore As Currency

    motivo = ""
    AzzeraMemoria
    Set db = CurrentDb

    ' ---- definizione
    Set rs = db.OpenRecordset("SELECT C.Descrizione, C.Sesso, C.AtletiDaStampare, L.Descrizione AS DescLoc " & _
        "FROM [ClassificheCombinate] AS C INNER JOIN [Località] AS L ON C.[IdLocalità]=L.[IdLocalità] " & _
        "WHERE C.[IdLocalità]=" & idLoc & " AND C.[Numero]=" & Numero, dbOpenSnapshot)
    If rs.EOF Then
        rs.Close
        motivo = "La classifica combinata n. " & Numero & " non e' definita per questa manifestazione."
        Exit Function
    End If
    mDescrizione = Nz(rs!Descrizione, "")
    mManifestazione = Nz(rs!DescLoc, "")
    limite = Nz(rs!AtletiDaStampare, 3)
    Select Case Nz(rs!Sesso, "E")
        Case "F": sessi = "'F'"
        Case "M": sessi = "'M'"
        Case Else: sessi = "'F','M'"
    End Select
    rs.Close

    ' ---- gare da sommare, nell'ordine delle distanze
    Set posGara = CreateObject("Scripting.Dictionary")
    posGara.CompareMode = 1                ' 1 = maiuscole e minuscole uguali, come Access
    Set rs = db.OpenRecordset("SELECT G.[IdGara], D.[Descrizione] FROM [ClassificheCombinateGare] AS G " & _
        "INNER JOIN [Distanze] AS D ON G.[IdGara]=D.[IdGara] " & _
        "WHERE G.[IdLocalità]=" & idLoc & " AND G.[Numero]=" & Numero & " ORDER BY D.[Ordinamento]", dbOpenSnapshot)
    Do Until rs.EOF
        mNumGare = mNumGare + 1
        ReDim Preserve mGare(1 To mNumGare)
        ReDim Preserve mNomiGare(1 To mNumGare)
        mGare(mNumGare) = rs!IdGara
        mNomiGare(mNumGare) = Nz(rs!Descrizione, rs!IdGara)
        posGara.Add CStr(rs!IdGara), mNumGare
        rs.MoveNext
    Loop
    rs.Close
    If mNumGare < CLCOMB_MIN_GARE Then
        motivo = "La classifica """ & mDescrizione & """ ha " & mNumGare & " gare: ne servono almeno " & CLCOMB_MIN_GARE & "."
        Exit Function
    End If

    ' ---- risultati validi nelle gare scelte. Stesse condizioni della
    ' classifica dei due migliori punteggi (modClassificaDuePunteggi):
    ' master, non fuori gara, gara disputata e valida, punti tabellari > 0.
    Set indici = CreateObject("Scripting.Dictionary")
    indici.CompareMode = 1
    Set rs = db.OpenRecordset( _
        "SELECT a.[CodiceAtleta], a.[Atleta], a.[Sesso], a.[AnnoNascita], s.[Società], g.[IdGara], " & _
        "i.[PuntiTab], i.[OreG], i.[MinG], i.[SecG], i.[CentG] " & _
        "FROM ([Società] AS s INNER JOIN [MeetingAtleti] AS a ON s.[CodSocietà]=a.[CodSocietà]) " & _
        "INNER JOIN (([GareLocalità] AS g INNER JOIN [MeetingIscrizioni] AS i " & _
        "ON g.[IdGaraLocalità]=i.[IdGaraLocalità]) INNER JOIN [MeetingIscritti] AS m " & _
        "ON (i.[CodiceAtleta]=m.[CodiceAtleta]) AND (i.[IdLocalità]=m.[IdLocalità])) " & _
        "ON a.[CodiceAtleta]=i.[CodiceAtleta] " & _
        "WHERE g.[IdLocalità]=" & idLoc & " AND i.[IdLocalità]=" & idLoc & _
        " AND a.[TipoAtleta]='M' AND a.[Sesso] IN (" & sessi & ")" & _
        " AND i.[EsitoGara]=1 AND i.[GaraValida]=True AND m.[FuoriGara]=False AND i.[PuntiTab]>0" & _
        " AND g.[IdGara] IN (SELECT c.[IdGara] FROM [ClassificheCombinateGare] AS c" & _
        " WHERE c.[IdLocalità]=" & idLoc & " AND c.[Numero]=" & Numero & ")", dbOpenSnapshot)
    Do Until rs.EOF
        Codice = CStr(rs!CodiceAtleta)
        If indici.Exists(Codice) Then
            r = indici(Codice)
        Else
            nTutte = nTutte + 1
            r = nTutte
            ReDim Preserve Tutte(1 To nTutte)
            Tutte(r).Codice = Codice
            Tutte(r).Atleta = Nz(rs!Atleta, "")
            Tutte(r).Sesso = UCase$(Nz(rs!Sesso, ""))
            Tutte(r).anno = CStr(Nz(rs!AnnoNascita, ""))
            Tutte(r).Societa = Nz(rs.Fields("Società").Value, "")
            ReDim Tutte(r).Punti(1 To mNumGare)
            ReDim Tutte(r).Tempi(1 To mNumGare)
            indici.Add Codice, r
        End If
        ' PuntiTab e' un Single: si riporta ai due decimali veri prima di sommare.
        ' Se la stessa gara e' stata disputata due volte vale il punteggio migliore.
        g = posGara(CStr(rs!IdGara))
        valore = CCur(Round(CDbl(rs!PuntiTab), 2))
        If valore > Tutte(r).Punti(g) Then
            Tutte(r).Punti(g) = valore
            Tutte(r).Tempi(g) = TestoTempo(Nz(rs!OreG, 0), Nz(rs!MinG, 0), Nz(rs!SecG, 0), Nz(rs!CentG, 0))
        End If
        rs.MoveNext
    Loop
    rs.Close

    ' ---- totali, ordine e posizioni, separatamente per sesso
    Set mIndice = CreateObject("Scripting.Dictionary")
    mIndice.CompareMode = 1
    If nTutte > 0 Then
        SommaPunti Tutte, nTutte
        SelezionaSesso Tutte, nTutte, "F", limite
        SelezionaSesso Tutte, nTutte, "M", limite
    End If
    ClCombCalcola = True
End Function

' Totale e miglior punteggio di ogni atleta. Chi non ha tutte le gare resta
' con Totale = 0 e quindi fuori dalla classifica.
Private Sub SommaPunti(ByRef Tutte() As RigaClComb, ByVal nTutte As Long)
    Dim r As Long, g As Integer, completo As Boolean, somma As Currency, massimo As Currency
    For r = 1 To nTutte
        completo = True: somma = 0: massimo = 0
        For g = 1 To mNumGare
            If Tutte(r).Punti(g) <= 0 Then completo = False
            somma = somma + Tutte(r).Punti(g)
            If Tutte(r).Punti(g) > massimo Then massimo = Tutte(r).Punti(g)
        Next g
        If completo Then Tutte(r).Totale = somma: Tutte(r).Migliore = massimo
    Next r
End Sub

' Ordina gli atleti completi di un sesso, assegna le posizioni e aggiunge a
' mRighe quelli entro il limite.
Private Sub SelezionaSesso(ByRef Tutte() As RigaClComb, ByVal nTutte As Long, _
                           ByVal Sesso As String, ByVal limite As Long)
    Dim Ordine() As Long, n As Long, r As Long, k As Long, corrente As Long, Posizione As Long

    ReDim Ordine(1 To nTutte)
    ' ordinamento per inserimento: ogni atleta va al suo posto fra i precedenti
    For r = 1 To nTutte
        If Tutte(r).Sesso = Sesso And Tutte(r).Totale > 0 Then
            k = n
            Do While k > 0
                If Not VienePrima(Tutte(r), Tutte(Ordine(k))) Then Exit Do
                Ordine(k + 1) = Ordine(k)
                k = k - 1
            Loop
            Ordine(k + 1) = r
            n = n + 1
        End If
    Next r

    For k = 1 To n
        corrente = Ordine(k)
        Posizione = k
        If k > 1 Then
            ' stesso totale e stesso miglior punteggio: stessa posizione
            If Tutte(corrente).Totale = Tutte(Ordine(k - 1)).Totale And _
               Tutte(corrente).Migliore = Tutte(Ordine(k - 1)).Migliore Then Posizione = Tutte(Ordine(k - 1)).Posizione
        End If
        Tutte(corrente).Posizione = Posizione
        If Posizione > limite Then Exit For
        Tutte(corrente).Categoria = CategoriaMaster(Sesso, Tutte(corrente).anno)
        mQuante = mQuante + 1
        ReDim Preserve mRighe(1 To mQuante)
        mRighe(mQuante) = Tutte(corrente)
        mIndice.Add Tutte(corrente).Codice, mQuante
    Next k
End Sub

' True se "a" precede "b": totale, poi miglior punteggio, poi nome (il nome
' decide solo l'ordine di stampa dei pari merito, non la posizione).
Private Function VienePrima(ByRef a As RigaClComb, ByRef b As RigaClComb) As Boolean
    If a.Totale <> b.Totale Then
        VienePrima = (a.Totale > b.Totale)
    ElseIf a.Migliore <> b.Migliore Then
        VienePrima = (a.Migliore > b.Migliore)
    Else
        VienePrima = (StrComp(a.Atleta, b.Atleta, vbTextCompare) < 0)
    End If
End Function

' Categoria master (es. M45) dalla tabella Categorie: solo da mostrare.
Private Function CategoriaMaster(ByVal Sesso As String, ByVal anno As String) As String
    If Len(anno) = 0 Then Exit Function
    CategoriaMaster = Nz(DLookup("Categoria", "Categorie", "TipoAtleta='M' AND Sesso='" & Sesso & _
                                 "' AND AnnoNascita=" & CLng(anno)), "")
End Function

' 01.10.23  oppure  1.02.03.45 se la gara supera l'ora
Private Function TestoTempo(ByVal Ore As Long, ByVal Minuti As Long, ByVal secondi As Long, ByVal Centesimi As Long) As String
    TestoTempo = IIf(Ore > 0, Ore & ".", "") & Format$(Minuti, "00") & "." & Format$(secondi, "00") & "." & Format$(Centesimi, "00")
End Function

Private Sub AzzeraMemoria()
    mNumGare = 0: mQuante = 0
    mDescrizione = "": mManifestazione = ""
    Erase mGare: Erase mNomiGare: Erase mRighe
    Set mIndice = Nothing
End Sub


' =============================================================================
'  LETTURA DELLA CLASSIFICA CALCOLATA
' =============================================================================

' ---- per codice atleta (report StampaClassificaCombinata)

' Posizione dell'atleta, 0 se non e' fra i selezionati.
Public Function ClCombPosizione(ByVal CodiceAtleta As Variant) As Long
    If mIndice Is Nothing Or IsNull(CodiceAtleta) Then Exit Function
    If mIndice.Exists(CStr(CodiceAtleta)) Then ClCombPosizione = mRighe(mIndice(CStr(CodiceAtleta))).Posizione
End Function

Public Function ClCombTotale(ByVal CodiceAtleta As Variant) As Currency
    If ClCombPosizione(CodiceAtleta) > 0 Then ClCombTotale = mRighe(mIndice(CStr(CodiceAtleta))).Totale
End Function

Public Function ClCombCategoria(ByVal CodiceAtleta As Variant) As String
    If ClCombPosizione(CodiceAtleta) > 0 Then ClCombCategoria = mRighe(mIndice(CStr(CodiceAtleta))).Categoria
End Function

' "100 Misti: 812,45 (01.10.23)   +   200 Misti: 799,10 (02.30.11)"
Public Function ClCombDettaglio(ByVal CodiceAtleta As Variant) As String
    If ClCombPosizione(CodiceAtleta) > 0 Then ClCombDettaglio = TestoDettaglio(mIndice(CStr(CodiceAtleta)))
End Function

Private Function TestoDettaglio(ByVal r As Long) As String
    Dim g As Integer
    For g = 1 To mNumGare
        TestoDettaglio = TestoDettaglio & IIf(g > 1, "   +   ", "") & mNomiGare(g) & ": " & _
                         Format$(mRighe(r).Punti(g), "0.00") & " (" & mRighe(r).Tempi(g) & ")"
    Next g
End Function

' ---- testata
Public Function ClCombDescrizione() As String
    ClCombDescrizione = mDescrizione
End Function

Public Function ClCombManifestazione() As String
    ClCombManifestazione = mManifestazione
End Function

' "Somma dei punti tabellari: 100 Misti + 200 Misti"
Public Function ClCombElencoGare() As String
    Dim g As Integer
    For g = 1 To mNumGare
        ClCombElencoGare = ClCombElencoGare & IIf(g > 1, " + ", "") & mNomiGare(g)
    Next g
    ClCombElencoGare = "Somma dei punti tabellari: " & ClCombElencoGare
End Function

Public Function ClCombNumGare() As Integer
    ClCombNumGare = mNumGare
End Function

Public Function ClCombNomeGara(ByVal g As Integer) As String
    ClCombNomeGara = mNomiGare(g)
End Function

' ---- per sesso e numero di riga (pagine online)

' Atleti selezionati di un sesso ("" = tutti e due).
Public Function ClCombQuanti(Optional ByVal Sesso As String = "") As Long
    Dim r As Long
    For r = 1 To mQuante
        If Len(Sesso) = 0 Or mRighe(r).Sesso = Sesso Then ClCombQuanti = ClCombQuanti + 1
    Next r
End Function

' Un dato della riga k (1..ClCombQuanti(Sesso)) della classifica di quel sesso.
'   campo: "pos", "atleta", "anno", "cat", "soc", "tot", "dettaglio",
'          oppure "g1", "g2", ... = punti e tempo nella gara 1, 2, ...
Public Function ClCombCampo(ByVal Sesso As String, ByVal k As Long, ByVal campo As String) As String
    Dim r As Long, n As Long, g As Integer
    For r = 1 To mQuante
        If mRighe(r).Sesso = Sesso Then n = n + 1
        If mRighe(r).Sesso = Sesso And n = k Then
            Select Case campo
                Case "pos": ClCombCampo = CStr(mRighe(r).Posizione)
                Case "atleta": ClCombCampo = mRighe(r).Atleta
                Case "anno": ClCombCampo = mRighe(r).anno
                Case "cat": ClCombCampo = mRighe(r).Categoria
                Case "soc": ClCombCampo = mRighe(r).Societa
                Case "tot": ClCombCampo = Format$(mRighe(r).Totale, "0.00")
                Case "dettaglio": ClCombCampo = TestoDettaglio(r)
                Case Else
                    g = CInt(mID$(campo, 2))
                    ClCombCampo = Format$(mRighe(r).Punti(g), "0.00") & " (" & mRighe(r).Tempi(g) & ")"
            End Select
            Exit Function
        End If
    Next r
End Function


' =============================================================================
'  STAMPA E PDF (pulsanti della maschera ClassificheCombinateDef)
' =============================================================================

' Anteprima di stampa di una definizione.
Public Sub ClCombAnteprima(ByVal idLoc As Long, ByVal Numero As Integer)
    If Not PreparaStampa(idLoc, Numero) Then Exit Sub
    DoCmd.OpenReport NOME_REPORT, acViewPreview
End Sub

' Salva il PDF in AppoggioFile\ClassificheCombinate\ e lo apre. Il nome
' contiene localita', numero della classifica e codice della manifestazione:
' gare diverse nello stesso luogo non si sovrascrivono.
Public Sub ClCombPdf(ByVal idLoc As Long, ByVal Numero As Integer)
    Dim cartella As String, NomeFile As String
    If Not PreparaStampa(idLoc, Numero) Then Exit Sub
    cartella = PercorsoDatabase & "AppoggioFile\ClassificheCombinate\"
    If Dir(PercorsoDatabase & "AppoggioFile", vbDirectory) = "" Then MkDir PercorsoDatabase & "AppoggioFile"
    If Dir(cartella, vbDirectory) = "" Then MkDir cartella
    NomeFile = cartella & NomefileLocalita() & "_combinata" & Numero & "_" & idLoc & ".pdf"
    Call ConvertReportToPDF(NOME_REPORT, , NomeFile, False, True)
End Sub

' Chiude l'anteprima, se aperta: legge la classifica in memoria e con un nuovo
' calcolo mostrerebbe dati mescolati.
Private Sub ChiudiStampa()
    If SysCmd(acSysCmdGetObjectState, acReport, NOME_REPORT) <> 0 Then DoCmd.Close acReport, NOME_REPORT
End Sub

' Calcola la classifica e controlla che ci sia qualcosa da stampare.
Private Function PreparaStampa(ByVal idLoc As Long, ByVal Numero As Integer) As Boolean
    Dim motivo As String
    ChiudiStampa
    If Not ClCombCalcola(idLoc, Numero, motivo) Then
        MsgBox motivo, vbExclamation, TITOLO_MSG
        Exit Function
    End If
    If ClCombQuanti() = 0 Then
        MsgBox "Nessun atleta ha ancora un risultato valido con punti tabellari in tutte le gare di """ & _
               mDescrizione & """.", vbInformation, TITOLO_MSG
        Exit Function
    End If
    PreparaStampa = True
End Function


' =============================================================================
'  PUBBLICAZIONE ONLINE
' =============================================================================

' Chiamata da Nuoto.CreaIndiceGare PRIMA di scrivere l'indice: ricalcola le
' classifiche con "Pubblicata" = Si', scrive le pagine e le carica sul sito.
' Le pagine vecchie si cancellano prima, cosi' l'indice (ClCombLinkHtml e
' modPubblicazioneWeb.ClassificheJson) collega solo quelle appena scritte.
'   percorsoWeb  AppoggioFile\web\<localita'>\ (con la barra finale)
' Un errore qui va nel registro e in un messaggio, ma non ferma l'indice.
Public Sub ClCombPubblicaOnline(ByVal percorsoWeb As String, ByVal NomeFileLoc As String)
    Dim idLoc As Long, n As Integer, motivo As String
    Dim nomi() As String, quanti As Integer, avvisi As String
    On Error GoTo errore

    ChiudiStampa
    idLoc = Forms!LocalitàDati!IdLocalità
    For n = 1 To CLCOMB_MAX
        If Dir(percorsoWeb & NomePagina(NomeFileLoc, n)) <> "" Then Kill percorsoWeb & NomePagina(NomeFileLoc, n)
        If ClCombDaPubblicare(idLoc, n) Then
            ' il calcolo si fa sempre: serve anche ad avvisare se non riesce
            If ClCombCalcola(idLoc, n, motivo) Then
                ' rev. 27/12/2026: pagina classica solo con la v2 spenta
                If Not SoloPubblicazioneV2() Then
                    ScriviPagina percorsoWeb & NomePagina(NomeFileLoc, n), NomeFileLoc
                    ReDim Preserve nomi(0 To quanti)
                    nomi(quanti) = NomePagina(NomeFileLoc, n)
                    quanti = quanti + 1
                End If
            Else
                avvisi = avvisi & vbCrLf & motivo
            End If
        End If
    Next n
    If quanti > 0 Then
        If Not UploadFTPElenco(percorsoWeb, nomi, "", True, motivo) Then avvisi = avvisi & vbCrLf & motivo
    End If

    ' nuova pubblicazione (v2): un file dati per classifica
    If PubblicazioneV2Attiva() Then Call PubblicaClassificheCombinateV2(idLoc)

    If Len(avvisi) > 0 Then
        RegistraEvento "modClassificheCombinate.ClCombPubblicaOnline", avvisi
        MsgBox "Classifiche combinate non pubblicate:" & avvisi, vbExclamation, TITOLO_MSG
    End If
    Exit Sub
errore:
    ' non GestisciErrore: riaccenderebbe gli avvisi di Access, che CreaIndiceGare
    ' tiene spenti fino alla fine
    motivo = Err.Description
    RegistraEvento "modClassificheCombinate.ClCombPubblicaOnline", motivo
    MsgBox "Classifiche combinate non pubblicate: " & motivo & vbCrLf & "Il resto dell'indice online prosegue.", vbExclamation, TITOLO_MSG
End Sub

' True se la definizione esiste ed e' segnata come pubblicata.
Public Function ClCombDaPubblicare(ByVal idLoc As Long, ByVal Numero As Integer) As Boolean
    ClCombDaPubblicare = Nz(DLookup("Pubblicata", "ClassificheCombinate", _
                                    "IdLocalità=" & idLoc & " AND Numero=" & Numero), False)
End Function

' Voci dell'indice classico (Nuoto.IndiceTurniHtml), una per pagina presente.
Public Function ClCombLinkHtml(ByVal percorsoWeb As String, ByVal NomeFileLoc As String) As String
    Dim n As Integer, idLoc As Long
    On Error GoTo errore
    idLoc = Forms!LocalitàDati!IdLocalità
    For n = 1 To CLCOMB_MAX
        If Dir(percorsoWeb & NomePagina(NomeFileLoc, n)) <> "" Then
            If ClCombDaPubblicare(idLoc, n) Then
                ClCombLinkHtml = ClCombLinkHtml & "<a class='list-group-item list-group-item-action list-group-item-danger' href='" & _
                    NomePagina(NomeFileLoc, n) & "'><i class='icon-trophy'></i>&nbsp;&nbsp;&nbsp;" & _
                    TestoHtml(Nz(DLookup("Descrizione", "ClassificheCombinate", "IdLocalità=" & idLoc & " AND Numero=" & n), "")) & "</a>" & vbCrLf
            End If
        End If
    Next n
    Exit Function
errore:
    RegistraEvento "modClassificheCombinate.ClCombLinkHtml", Err.Description
End Function

Private Function NomePagina(ByVal NomeFileLoc As String, ByVal Numero As Integer) As String
    NomePagina = NomeFileLoc & "_combinata" & Numero & ".htm"
End Function

' Pagina classica della classifica in memoria: stesso aspetto (testo a
' colonne, foglio di stile, ritorno ai turni) della classifica societa'.
Private Sub ScriviPagina(ByVal percorsoFile As String, ByVal NomeFileLoc As String)
    Dim canale As Integer, Sesso As Variant, k As Long
    Dim numErrore As Long, Dettaglio As String
    Const riga As String = "---------------------------------------------------------------------------"
    On Error GoTo errore

    canale = FreeFile
    Open percorsoFile For Output As #canale
    Print #canale, "<!DOCTYPE html><html><head><meta charset=""ISO-8859-1""><title>Risultati Nuoto " & NomeFileLoc & " - " & TestoHtml(mDescrizione) & "</title>"
    Print #canale, "<meta name=""viewport"" content=""width=device-width, initial-scale=1"">"
    Print #canale, "<link rel=""stylesheet"" href=""asset_risultati_web/css/style.css"">"
    Print #canale, "<script type='text/javascript'>window.onload = function () {setTimeout('location.reload(false)', 120000);}</script>"
    Print #canale, "</head><body><div class='container'><a id=""inizio""></a>"
    Print #canale, "<a class='ritorno-turni' href=./" & NomeFileLoc & ".htm>MENU TURNI</a><pre>"
    Print #canale, riga
    Print #canale, "- " & TestoHtml(UCase$(mDescrizione))
    Print #canale, "- " & TestoHtml(ClCombElencoGare())
    Print #canale, "Pos Atleta                         Anno Cat  Societa'                   Punti"
    Print #canale, riga
    If mQuante = 0 Then Print #canale, "   ---   CLASSIFICA NON ANCORA DISPONIBILE   ---"
    For Each Sesso In Array("F", "M")
        If ClCombQuanti(Sesso) > 0 Then
            Print #canale, ""
            Print #canale, "   ---   " & IIf(Sesso = "F", "FEMMINE", "MASCHI") & "   ---"
            Print #canale, ""
            For k = 1 To ClCombQuanti(Sesso)
                Print #canale, Colonna(ClCombCampo(Sesso, k, "pos"), 3) & " " & _
                               Colonna(ClCombCampo(Sesso, k, "atleta"), 30) & " " & _
                               Colonna(ClCombCampo(Sesso, k, "anno"), 4) & " " & _
                               Colonna(ClCombCampo(Sesso, k, "cat"), 4) & " " & _
                               Colonna(ClCombCampo(Sesso, k, "soc"), 22) & " " & _
                               Right$(Space$(9) & ClCombCampo(Sesso, k, "tot"), 9)
                Print #canale, "    " & TestoHtml(ClCombCampo(Sesso, k, "dettaglio"))
            Next k
        End If
    Next Sesso
    Print #canale, "</pre></div></body></html>"
    Close #canale
    Exit Sub
errore:
    ' chiude il file e rilancia lo stesso errore a chi ha chiamato
    numErrore = Err.Number: Dettaglio = Err.Description
    On Error Resume Next
    If canale <> 0 Then Close #canale
    On Error GoTo 0
    Err.Raise numErrore, "ScriviPagina", Dettaglio
End Sub

' Testo tagliato o completato con spazi a "larghezza" caratteri, sicuro in HTML
' (la lunghezza si calcola prima di proteggere i caratteri speciali).
Private Function Colonna(ByVal Testo As String, ByVal larghezza As Integer) As String
    Colonna = TestoHtml(Left$(Testo & Space$(larghezza), larghezza))
End Function

Private Function TestoHtml(ByVal Testo As String) As String
    TestoHtml = Replace(Replace(Replace(Testo, "&", "&amp;"), "<", "&lt;"), ">", "&gt;")
End Function


' =============================================================================
'  VOCE DI MENU
' =============================================================================

' Da lanciare UNA volta dalla finestra Immediata, in modalita' manutenzione:
'     ? ClCombAggiungiVoceMenu()
' Aggiunge "Classifiche combinate a punti" in fondo al menu Risultati (visibile
' solo con una manifestazione aperta). Se la voce c'e' gia' non la raddoppia.
' La stessa cosa si puo' fare a mano da Utility > Gestione menu, con azione
' =ApriForm("ClassificheCombinateDef").
Public Function ClCombAggiungiVoceMenu() As Boolean
    Const TAG_RISULTATI As String = "mnuDBN0037"
    On Error GoTo errore
    Call DBMMenuAggiungiVoceDaCodice(NOME_BARRA_MENU, TAG_RISULTATI, "Classifiche combinate a punti", _
        "=ApriForm(""ClassificheCombinateDef"")", "Premiazioni per somma dei punti tabellari di piu' gare", _
        False, True, False, True)
    DBMMenuApplicaStruttura True
    ClCombAggiungiVoceMenu = True
    Exit Function
errore:
    GestisciErrore "modClassificheCombinate.ClCombAggiungiVoceMenu"
End Function
