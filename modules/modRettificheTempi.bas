Attribute VB_Name = "modRettificheTempi"
Option Compare Database
Option Explicit
' =============================================================================
' modRettificheTempi
'
' SCOPO
'   Gestisce la rettifica del tempo finale decisa dai giudici, inserita a mano
'   nella maschera RisultatiConRegistrazione.
'   - RegistraRettifica: segna il tempo come rettificato in MeetingIscrizioni
'     (flagTempoRettificato = Si') e conserva in TempoOrigine il tempo che c'era
'     prima della PRIMA rettifica (di solito quello del cronometro).
'     Se il tempo viene riportato al valore originale, la rettifica si annulla.
'   - AllineaUltimoPassaggio: porta l'ultimo passaggio dell'atleta al tempo
'     finale e ricalcola il suo parziale. Se l'ultimo passaggio manca ma ci sono
'     passaggi intermedi, lo crea con il tempo dei giudici.
'   - DescrizioneRettifica: testo da mostrare in maschera (vuoto se il tempo
'     non e' rettificato).
'
' PERCHE'
'   DBCrono, al trasferimento, non sovrascrive i tempi con flagTempoRettificato
'   (salvo richiesta esplicita). Senza questo modulo la rettifica cambiava solo
'   MeetingIscrizioni e lasciava l'ultimo passaggio con il tempo del cronometro.
'
' TABELLE (backend)
'   MeetingIscrizioni: OreG, MinG, SecG, CentG, TempoGara, NumPassaggi,
'                      Registrazione, flagTempoRettificato, TempoOrigine
'   Passaggi: Tempo (testo mm.ss.cc oppure h.mm.ss.cc), Ore, Min, Sec, Cent,
'             Parziale (testo, secondi "#.00"), NumPassaggio, PassaggioPost,
'             UltimoPassaggio, Distanza, Registrazione, Valido, Squalifica
'   GareLocalita' + Distanze: metri totali della gara (per il passaggio creato)
'
' LOGICA DEL PARZIALE (la stessa delle query esistenti)
'   Il parziale di un passaggio = suo tempo - tempo del passaggio precedente.
'   Il precedente e' il passaggio il cui PassaggioPost e' uguale al
'   NumPassaggio di quello corrente. Se non c'e', si usa il passaggio con il
'   NumPassaggio piu' alto tra quelli inferiori e gli si corregge PassaggioPost.
'
' STESSO FILE IN DBMASTER E DBMEETING: le costanti DAO sono private qui
' dentro, cosi' il modulo non dipende dai moduli di costanti dei due
' applicativi. Solo late binding.
'
' REGISTRO MODIFICHE
'   17/12/2026  Prima versione (progetto rettifiche e passaggi).
'   17/12/2026  Ritorno al tempo originale: annulla la rettifica e riallinea
'               l'ultimo passaggio (richiesta di Fabio).
'   17/12/2026  Passaggio creato: copia i campi propri di DBMeeting (IdGara,
'               GruppoEta, IdGaraLocalitaOri) se presenti. Il file resta
'               identico nei due applicativi.
' =============================================================================

Private Const RT_dbOpenDynaset As Long = 2
Private Const RT_dbOpenSnapshot As Long = 4
Private Const RT_dbFailOnError As Long = 128

' Differenza minima (in secondi) perche' due tempi siano considerati diversi.
Private Const RT_TOLLERANZA As Double = 0.005

' -----------------------------------------------------------------------------
' RegistraRettifica
'   Da chiamare dopo il salvataggio del risultato, quando il tempo e' cambiato.
'   Non fa nulla se il tempo precedente o quello nuovo sono 0 (primo
'   inserimento, assenza, squalifica): in quei casi non e' una rettifica.
' -----------------------------------------------------------------------------
Public Sub RegistraRettifica(ByVal idGaraLoc As Long, ByVal codAtleta As String, _
                             ByVal tempoPrecedente As Double, ByVal tempoNuovo As Double, _
                             Optional ByVal allineaPassaggi As Boolean = True)
    Dim db As Object, ris As Object, condizione As String, tempoOriginale As Double
    On Error GoTo errore

    If tempoPrecedente <= 0 Or tempoNuovo <= 0 Then Exit Sub
    If Abs(tempoNuovo - tempoPrecedente) < RT_TOLLERANZA Then Exit Sub

    Set db = CurrentDb
    condizione = " WHERE [IdGaraLocalità] = " & idGaraLoc & _
                 " AND [CodiceAtleta] = " & RT_TestoSql(codAtleta)

    ' 0) Ritorno al tempo originale: se il tempo era gia' rettificato e quello
    '    nuovo e' uguale a TempoOrigine, si annulla la rettifica (flag spento,
    '    TempoOrigine azzerato) come se il tempo non fosse mai stato cambiato.
    '    Il riallineamento riporta anche l'ultimo passaggio e il suo parziale
    '    al tempo originale.
    Set ris = db.OpenRecordset("SELECT flagTempoRettificato, TempoOrigine FROM MeetingIscrizioni" & _
                               condizione, RT_dbOpenSnapshot)
    If Not ris.EOF Then
        If Nz(ris.Fields("flagTempoRettificato"), False) Then
            tempoOriginale = Nz(ris.Fields("TempoOrigine"), 0)
        End If
    End If
    ris.Close
    If tempoOriginale > 0 And Abs(tempoNuovo - tempoOriginale) < RT_TOLLERANZA Then
        db.Execute "UPDATE MeetingIscrizioni SET flagTempoRettificato = False, TempoOrigine = 0" & _
                   condizione, RT_dbFailOnError
        RegistraEvento "RegistraRettifica", "Gara " & idGaraLoc & ", atleta " & codAtleta & _
                       ": rettifica annullata, ripristinato il tempo originale " & RT_TestoTempo(tempoNuovo)
        If allineaPassaggi Then AllineaUltimoPassaggio idGaraLoc, codAtleta
        GoTo uscita
    End If

    ' 1) Tempo originale: solo alla prima rettifica (flag ancora spento),
    '    cosi' dopo piu' correzioni resta il tempo del cronometro.
    db.Execute "UPDATE MeetingIscrizioni SET TempoOrigine = " & NumeroSql(tempoPrecedente) & _
               condizione & " AND [flagTempoRettificato] = False", RT_dbFailOnError
    ' 2) Flag di rettifica.
    db.Execute "UPDATE MeetingIscrizioni SET flagTempoRettificato = True" & condizione, RT_dbFailOnError

    RegistraEvento "RegistraRettifica", "Gara " & idGaraLoc & ", atleta " & codAtleta & _
                   ": " & RT_TestoTempo(tempoPrecedente) & " -> " & RT_TestoTempo(tempoNuovo)

    If allineaPassaggi Then AllineaUltimoPassaggio idGaraLoc, codAtleta

uscita:
    Set ris = Nothing
    Set db = Nothing
    Exit Sub
errore:
    GestisciErrore "RegistraRettifica", "Gara " & idGaraLoc & ", atleta " & codAtleta
    Resume uscita
End Sub

' -----------------------------------------------------------------------------
' AllineaUltimoPassaggio
'   Porta l'ultimo passaggio al tempo finale di MeetingIscrizioni e ne
'   ricalcola il parziale. Restituisce True se ha aggiornato o creato il
'   passaggio, False se non c'era niente da fare.
' -----------------------------------------------------------------------------
Public Function AllineaUltimoPassaggio(ByVal idGaraLoc As Long, ByVal codAtleta As String) As Boolean
    Dim db As Object, ris As Object, pas As Object, recPrec As Object
    Dim condizione As String, vOre As Long, vMin As Long, vSec As Long, vCent As Long
    Dim numFinale As Long, vReg As Variant, testoTempoFinale As String
    Dim numMassimo As Long, lngMetri As Long, valParziale As Double, creato As Boolean
    Dim campiExtra As Variant, valExtra() As Variant, k As Long
    On Error GoTo errore

    Set db = CurrentDb
    condizione = " WHERE [IdGaraLocalità] = " & idGaraLoc & _
                 " AND [CodiceAtleta] = " & RT_TestoSql(codAtleta)

    ' Tempo finale dell'atleta.
    Set ris = db.OpenRecordset("SELECT OreG, MinG, SecG, CentG, TempoGara, NumPassaggi, Registrazione " & _
                               "FROM MeetingIscrizioni" & condizione, RT_dbOpenSnapshot)
    If ris.EOF Then GoTo uscita
    If Nz(ris.Fields("TempoGara"), 0) <= 0 Then GoTo uscita          ' assente o squalificato: non si tocca
    vOre = Nz(ris.Fields("OreG"), 0): vMin = Nz(ris.Fields("MinG"), 0)
    vSec = Nz(ris.Fields("SecG"), 0): vCent = Nz(ris.Fields("CentG"), 0)
    numFinale = Nz(ris.Fields("NumPassaggi"), 0)
    vReg = ris.Fields("Registrazione")
    ris.Close
    testoTempoFinale = TestoTempoPassaggio(vOre, vMin, vSec, vCent)

    ' Passaggi dell'atleta in quella gara, in ordine.
    Set pas = db.OpenRecordset("SELECT * FROM Passaggi" & condizione & _
                               " ORDER BY NumPassaggio", RT_dbOpenDynaset)
    If pas.EOF Then GoTo uscita                              ' solo tempo finale: niente da fare

    ' Cerca l'ultimo passaggio, in quest'ordine:
    '   1) il flag UltimoPassaggio;
    '   2) la distanza uguale ai metri totali della gara;
    '   3) il numero atteso (MeetingIscrizioni.NumPassaggi), solo se non e'
    '      inferiore al numero piu' alto gia' presente.
    lngMetri = MetriGara(db, idGaraLoc)
    pas.MoveLast
    numMassimo = Nz(pas.Fields("NumPassaggio"), 0)
    pas.FindFirst "[UltimoPassaggio] = True"
    If pas.NoMatch And lngMetri > 0 Then pas.FindFirst "[Distanza] = " & lngMetri
    If pas.NoMatch And numFinale >= numMassimo Then pas.FindFirst "[NumPassaggio] = " & numFinale

    If pas.NoMatch Then
        If numFinale > 0 And numFinale < numMassimo Then
            ' Dati incoerenti (passaggi oltre il numero atteso): non tocco niente.
            RegistraEvento "AllineaUltimoPassaggio", "Ultimo passaggio non riconosciuto: gara " & _
                           idGaraLoc & ", atleta " & codAtleta & " (attesi " & numFinale & _
                           ", presente il n. " & numMassimo & ")"
            GoTo uscita
        End If
        ' Manca il passaggio finale ma ci sono intermedi: lo creo.
        If numFinale <= 0 Then numFinale = numMassimo + 1
        ' Campi che esistono solo in alcuni archivi (DBMeeting: IdGara,
        ' GruppoEta, IdGaraLocalitaOri): li copio dall'ultimo passaggio gia'
        ' presente dello stesso atleta. In DBMaster non ci sono e si saltano.
        campiExtra = Array("IdGara", "GruppoEta", "IdGaraLocalitaOri")
        ReDim valExtra(UBound(campiExtra))
        pas.MoveLast
        For k = 0 To UBound(campiExtra)
            valExtra(k) = Null
            If RT_CampoPresente(pas, CStr(campiExtra(k))) Then valExtra(k) = pas.Fields(CStr(campiExtra(k))).Value
        Next k
        pas.AddNew
        For k = 0 To UBound(campiExtra)
            If RT_CampoPresente(pas, CStr(campiExtra(k))) Then pas.Fields(CStr(campiExtra(k))).Value = valExtra(k)
        Next k
        pas.Fields("IdGaraLocalità") = idGaraLoc
        pas.Fields("CodiceAtleta") = codAtleta
        pas.Fields("Registrazione") = vReg
        pas.Fields("Distanza") = lngMetri
        pas.Fields("NumPassaggio") = numFinale
        pas.Fields("PassaggioPost") = numFinale + 1
        pas.Fields("Valido") = True
        pas.Fields("Squalifica") = False
        creato = True
    Else
        pas.Edit
    End If
    pas.Fields("UltimoPassaggio") = True
    pas.Fields("Tempo") = testoTempoFinale
    pas.Fields("Ore") = vOre
    pas.Fields("Min") = vMin
    pas.Fields("Sec") = vSec
    pas.Fields("Cent") = vCent
    numFinale = pas.Fields("NumPassaggio")
    pas.Update
    pas.Close

    ' Passaggio precedente: quello che "punta" al finale con PassaggioPost...
    Set recPrec = db.OpenRecordset("SELECT * FROM Passaggi" & condizione & _
                                " AND [PassaggioPost] = " & numFinale & _
                                " AND [NumPassaggio] < " & numFinale, RT_dbOpenDynaset)
    If recPrec.EOF Then
        ' ...altrimenti il piu' alto tra quelli inferiori, a cui correggo PassaggioPost.
        recPrec.Close
        Set recPrec = db.OpenRecordset("SELECT TOP 1 * FROM Passaggi" & condizione & _
                                    " AND [NumPassaggio] < " & numFinale & _
                                    " ORDER BY NumPassaggio DESC", RT_dbOpenDynaset)
        If Not recPrec.EOF Then
            recPrec.Edit
            recPrec.Fields("PassaggioPost") = numFinale
            recPrec.Update
        End If
    End If

    ' Parziale dell'ultimo passaggio.
    If recPrec.EOF Then
        valParziale = SecondiTotali(vOre, vMin, vSec, vCent)        ' unico passaggio
    Else
        valParziale = SecondiTotali(vOre, vMin, vSec, vCent) - _
                   SecondiTotali(Nz(recPrec.Fields("Ore"), 0), Nz(recPrec.Fields("Min"), 0), Nz(recPrec.Fields("Sec"), 0), Nz(recPrec.Fields("Cent"), 0))
    End If
    recPrec.Close
    db.Execute "UPDATE Passaggi SET Parziale = '" & Format(valParziale, "#.00") & "'" & condizione & _
               " AND [NumPassaggio] = " & numFinale, RT_dbFailOnError

    If creato Then
        RegistraEvento "AllineaUltimoPassaggio", "Creato passaggio finale mancante: gara " & _
                       idGaraLoc & ", atleta " & codAtleta & ", tempo " & testoTempoFinale
    End If
    AllineaUltimoPassaggio = True

uscita:
    On Error Resume Next
    Set ris = Nothing: Set pas = Nothing: Set recPrec = Nothing: Set db = Nothing
    Exit Function
errore:
    GestisciErrore "AllineaUltimoPassaggio", "Gara " & idGaraLoc & ", atleta " & codAtleta
    Resume uscita
End Function

' -----------------------------------------------------------------------------
' DescrizioneRettifica
'   Restituisce per esempio "Tempo rettificato (crono 1.02.35)" oppure "" se
'   il tempo non e' rettificato. Usata dalla maschera dei risultati.
' -----------------------------------------------------------------------------
Public Function DescrizioneRettifica(ByVal idGaraLoc As Long, ByVal codAtleta As String) As String
    Dim ris As Object
    On Error GoTo errore
    Set ris = CurrentDb.OpenRecordset("SELECT flagTempoRettificato, TempoOrigine FROM MeetingIscrizioni " & _
                                      "WHERE [IdGaraLocalità] = " & idGaraLoc & _
                                      " AND [CodiceAtleta] = " & RT_TestoSql(codAtleta), RT_dbOpenSnapshot)
    If Not ris.EOF Then
        If Nz(ris.Fields("flagTempoRettificato"), False) Then
            DescrizioneRettifica = "Tempo rettificato"
            If Nz(ris.Fields("TempoOrigine"), 0) > 0 Then _
                DescrizioneRettifica = DescrizioneRettifica & " (crono " & RT_TestoTempo(ris.Fields("TempoOrigine")) & ")"
        End If
    End If
    ris.Close
    Exit Function
errore:
    ' Solo informativa: se i campi mancano non si blocca la maschera.
    DescrizioneRettifica = ""
End Function

' ---------------------------- funzioni di servizio ---------------------------

' Metri totali della gara (Distanze.Metri), usati come Distanza del passaggio finale.
Private Function MetriGara(ByVal db As Object, ByVal idGaraLoc As Long) As Long
    Dim ris As Object
    Set ris = db.OpenRecordset("SELECT Distanze.Metri FROM GareLocalità INNER JOIN Distanze " & _
                               "ON GareLocalità.IdGara = Distanze.IdGara " & _
                               "WHERE GareLocalità.IdGaraLocalità = " & idGaraLoc, RT_dbOpenSnapshot)
    If Not ris.EOF Then MetriGara = Nz(ris.Fields("Metri"), 0)
    ris.Close
End Function

Private Function SecondiTotali(ByVal vOre As Long, ByVal vMin As Long, ByVal vSec As Long, ByVal vCent As Long) As Double
    SecondiTotali = vOre * 3600# + vMin * 60# + vSec + vCent / 100#
End Function

' Formato del campo Passaggi.Tempo, come nella maschera Passaggi.
Private Function TestoTempoPassaggio(ByVal vOre As Long, ByVal vMin As Long, ByVal vSec As Long, ByVal vCent As Long) As String
    If vOre > 0 Then
        TestoTempoPassaggio = Format(vOre, "0") & "." & Format(vMin, "00") & "." & Format(vSec, "00") & "." & Format(vCent, "00")
    Else
        TestoTempoPassaggio = Format(vMin, "00") & "." & Format(vSec, "00") & "." & Format(vCent, "00")
    End If
End Function

' Tempo in secondi -> testo leggibile (m.ss.cc).
Private Function RT_TestoTempo(ByVal secTempo As Double) As String
    Dim Centesimi As Long
    Centesimi = CLng(secTempo * 100)
    RT_TestoTempo = (Centesimi \ 6000) & "." & Format((Centesimi \ 100) Mod 60, "00") & "." & Format(Centesimi Mod 100, "00")
End Function

' Testo tra apici per SQL (raddoppia gli apici interni).
Private Function RT_TestoSql(ByVal vTesto As String) As String
    RT_TestoSql = "'" & Replace(vTesto, "'", "''") & "'"
End Function

' Numero con il punto decimale per SQL, indipendente dalle impostazioni internazionali.
Private Function NumeroSql(ByVal vTesto As Double) As String
    NumeroSql = Trim$(Str$(vTesto))
End Function

' True se il recordset ha un campo con quel nome (serve perche' le tabelle
' Passaggi di DBMaster e DBMeeting non hanno esattamente gli stessi campi).
Private Function RT_CampoPresente(ByVal rs As Object, ByVal nomeCampo As String) As Boolean
    Dim fld As Object
    On Error Resume Next
    Set fld = rs.Fields(nomeCampo)
    RT_CampoPresente = (Err.Number = 0)
    Err.Clear
End Function
