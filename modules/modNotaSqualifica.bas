Attribute VB_Name = "modNotaSqualifica"
Option Compare Database
Option Explicit
' =============================================================================
' modNotaSqualifica   (creato il 02/01/2027, richiesta di Fabio)
'
' SCOPO
'   Testo facoltativo da affiancare alla descrizione ufficiale della squalifica
'   (es. "Arrivo irregolare - frazione dorso"). Compare SOLO nelle stampe e nei
'   risultati online: i file per la FIN e per la UISP continuano a portare il
'   solo codice. Riguarda le gare individuali; nelle staffette l'infrazione e'
'   gia' identificata dallo staffettista segnato.
'   File IDENTICO in DBMeeting e in DBMaster, come la maschera
'   PrecisazioneSqualifica: se si corregge qui va copiato anche nell'altro.
'
' DOVE SI TROVA CHE COSA
'   - il testo sta in MeetingIscrizioni.NotaSqualifica (un solo posto). Il campo
'     lo aggiunge l'aggiornamento degli archivi (Utility) con le due funzioni
'     qui sotto;
'   - la maschera si apre solo se l'operatore lo chiede: tasto N nella maschera
'     per batteria, pulsante "Nota squal." nella scheda dell'atleta;
'   - descrizione e nota vengono unite da DescrizioneSqualifica
'     (modTracciatoFin), chiamata dalle query dei risultati;
'   - se la squalifica viene tolta o cambia tipo la nota si cancella da sola
'     (modRisultatiGara.SalvaRisultato e Form_BeforeUpdate della scheda).
'
' Solo late binding: gli oggetti DAO sono dichiarati As Object.
' =============================================================================

' Lunghezza massima del testo = lunghezza del campo. Per allungarlo non basta
' cambiare qui: serve una nuova revisione degli archivi.
Public Const NOTA_SQ_MAX As Long = 60

Private Const CAMPO_NOTA As String = "NotaSqualifica"
Private Const MASCHERA_NOTA As String = "PrecisazioneSqualifica"
Private Const NS_dbText As Long = 10              ' tipo DAO "testo"

' Dati scambiati con la maschera, validi solo mentre e' aperta.
Private mAtleta As String
Private mGara As String
Private mCodSqualifica As Long
Private mMisti As Boolean
Private mTesto As String
Private mConfermata As Boolean


' =============================================================================
'  1) RICHIESTA ALL'OPERATORE
' =============================================================================

' -----------------------------------------------------------------------------
' ChiediNotaSqualifica
'   Apre la maschera e aspetta la risposta. testo entra con la nota attuale ed
'   esce con quella nuova ("" = nessuna nota). True solo se l'operatore ha
'   confermato un testo diverso: in quel caso chi chiama scrive in archivio
'   (la maschera non scrive niente).
' -----------------------------------------------------------------------------
Public Function ChiediNotaSqualifica(ByVal AtletaTxt As String, ByVal GaraTxt As String, ByVal codSq As Long, _
                                     ByVal CodGara As String, ByRef Testo As String) As Boolean
    Dim primaTxt As String
    primaTxt = Testo
    mAtleta = AtletaTxt
    mGara = GaraTxt
    mCodSqualifica = codSq
    mMisti = GaraMisti(CodGara)
    mTesto = Testo
    mConfermata = False
    DoCmd.OpenForm MASCHERA_NOTA, , , , , acDialog      ' si ferma qui fino alla chiusura
    If Not mConfermata Then Exit Function
    Testo = mTesto
    ChiediNotaSqualifica = (StrComp(Testo, primaTxt, vbBinaryCompare) <> 0)
End Function

' Gara individuale a stile misto: il codice (Distanze.IdGara) finisce con MX,
' MI o MS. Le gare Australiana hanno codici che iniziano con "aus".
Private Function GaraMisti(ByVal CodGara As String) As Boolean
    If UCase$(CodGara) Like "AUS*" Then Exit Function
    Select Case UCase$(Right$(Trim$(CodGara), 2))
        Case "MX", "MI", "MS": GaraMisti = True
    End Select
End Function


' =============================================================================
'  2) FUNZIONI USATE DALLA MASCHERA PrecisazioneSqualifica
' =============================================================================

Public Function NotaSqAtleta() As String
    NotaSqAtleta = mAtleta & IIf(Len(mGara) > 0, "  -  " & mGara, "")
End Function

Public Function NotaSqTesto() As String
    NotaSqTesto = mTesto
End Function

Public Function NotaSqMisti() As Boolean
    NotaSqMisti = mMisti
End Function

' Come uscira' nelle stampe. Senza nota = la sola descrizione ufficiale.
Public Function NotaSqAnteprima(ByVal Testo As String) As String
    NotaSqAnteprima = DescrizioneSqualifica(mCodSqualifica, "", PulisciNotaSqualifica(Testo))
End Function

Public Sub NotaSqConferma(ByVal Testo As String)
    mTesto = PulisciNotaSqualifica(Testo)
    mConfermata = True
End Sub

' Un testo solo su una riga, senza spazi ai lati.
Public Function PulisciNotaSqualifica(ByVal Testo As String) As String
    PulisciNotaSqualifica = Trim$(Replace(Replace(Testo, vbCr, " "), vbLf, " "))
End Function

' -----------------------------------------------------------------------------
' AggiungiFrazione
'   Pulsanti delle gare miste. Casella vuota: "frazione dorso". Premendone un
'   altro: "frazione dorso, rana" (infrazione plurima). Un testo gia' scritto a
'   mano resta e la frazione si accoda. Una frazione gia' presente non si ripete.
' -----------------------------------------------------------------------------
Public Function AggiungiFrazione(ByVal Testo As String, ByVal Stile As String) As String
    Dim t As String
    t = PulisciNotaSqualifica(Testo)
    If InStr(1, t, Stile, vbTextCompare) > 0 Then
        AggiungiFrazione = t
    ElseIf Len(t) = 0 Then
        AggiungiFrazione = "frazione " & Stile
    ElseIf InStr(1, t, "frazione ", vbTextCompare) > 0 Then
        AggiungiFrazione = t & ", " & Stile
    Else
        AggiungiFrazione = t & " frazione " & Stile
    End If
End Function


' =============================================================================
'  3) CAMPO NEGLI ARCHIVI (chiamate dall'aggiornamento di struttura, Utility)
' =============================================================================

' True se nell'archivio aperto manca il campo. Guarda solo la tabella vera, non
' i collegamenti; se la tabella non c'e' non manca niente.
Public Function MancaCampoNotaSqualifica(ByVal db As Object) As Boolean
    Dim td As Object
    Set td = TabellaIscrizioni(db)
    If td Is Nothing Then Exit Function
    MancaCampoNotaSqualifica = Not CampoPresente(td)
End Function

' Aggiunge il campo se manca. True se l'ha creato.
Public Function CreaCampoNotaSqualifica(ByVal db As Object) As Boolean
    Dim td As Object, campo As Object
    Set td = TabellaIscrizioni(db)
    If td Is Nothing Then Exit Function
    If CampoPresente(td) Then Exit Function
    Set campo = td.CreateField(CAMPO_NOTA, NS_dbText, NOTA_SQ_MAX)
    campo.AllowZeroLength = True
    td.Fields.Append campo
    CreaCampoNotaSqualifica = True
End Function

' Il collegamento nel programma ricorda i campi che la tabella aveva quando e'
' stato fatto: se l'archivio e' stato aggiornato da un'altra postazione va
' rinfrescato, altrimenti query e maschere chiederebbero il valore del campo.
Public Sub RinfrescaLinkNotaSqualifica(ByVal td As Object)
    If StrComp(td.Name, "MeetingIscrizioni", vbTextCompare) <> 0 Then Exit Sub
    If Len(td.Connect) = 0 Then Exit Sub
    If Not CampoPresente(td) Then td.RefreshLink
End Sub

Private Function TabellaIscrizioni(ByVal db As Object) As Object
    Dim td As Object
    For Each td In db.TableDefs
        If StrComp(td.Name, "MeetingIscrizioni", vbTextCompare) = 0 And Len(td.Connect) = 0 Then
            Set TabellaIscrizioni = td
            Exit Function
        End If
    Next td
End Function

Private Function CampoPresente(ByVal td As Object) As Boolean
    Dim campo As Object
    For Each campo In td.Fields
        If StrComp(campo.Name, CAMPO_NOTA, vbTextCompare) = 0 Then CampoPresente = True: Exit Function
    Next campo
End Function
