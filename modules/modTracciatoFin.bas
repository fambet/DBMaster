Attribute VB_Name = "modTracciatoFin"
Option Compare Database
Option Explicit
' =============================================================================
' modTracciatoFin   (creato il 02/01/2027)
'
' SCOPO
'   Codici delle squalifiche secondo il tracciato dei risultati FIN (documento
'   2025 NU-AGO-MAS-PROP, Rev. 6 del 03/03/2026). File IDENTICO in DBMeeting e
'   in DBMaster: se si corregge qui va copiato anche nell'altro programma.
'
' CHE COSA E' CAMBIATO CON LA REV. 6
'   - nuovo tipo P = infrazione plurima (prima stava insieme alla falsa
'     partenza);
'   - il RITIRATO non e' piu' uno Status (lettera R tolta): e' una squalifica
'     (Status S) con motivazione T = gara non terminata;
'   - staffetta squalificata: il primo atleta resta con Status "_" (tempo
'     valido) se l'infrazione e' di un altro staffettista.
'
' COME SONO REGISTRATI NEGLI ARCHIVI (MeetingIscrizioni e Staffette)
'   EsitoGara = 3 (squalificato) e CodiceSqualifica = codice qui sotto. Il
'   ritirato e' quindi EsitoGara 3 con CodiceSqualifica 9. I vecchi esiti
'   "ritirato" (4 in DBMaster, 5 in DBMeeting) vengono convertiti una volta
'   sola dall'aggiornamento degli archivi (vedi ConvertiRitirati).
'
' PER AGGIUNGERE UN TIPO DI SQUALIFICA
'   1) una riga in AllineaTabellaSqualifiche;
'   2) una voce in ElencoEsitiBatteria (elenco della maschera per batteria);
'   3) un pulsante nel gruppo Squalifica di RisultatiConRegistrazione e di
'      StaffetteRisultati (OptionValue = codice).
'
' Solo late binding: gli oggetti DAO sono dichiarati As Object.
' =============================================================================

' Codici usati dalle regole del programma (MeetingIscrizioni.CodiceSqualifica).
Public Const SQ_FALSA_PARTENZA As Long = 1
Public Const SQ_CAMBIO_ANTICIPATO As Long = 3
Public Const SQ_INDISCIPLINA As Long = 7
Public Const SQ_PLURIMA As Long = 8
Public Const SQ_RITIRATO As Long = 9

' EsitoGara, valori uguali nei due programmi (assente invece e' diverso).
Private Const ESITO_VALIDO_TF As Long = 1
Private Const ESITO_SQUALIFICATO_TF As Long = 3

' Costanti DAO private (late binding).
Private Const TF_dbOpenDynaset As Long = 2
Private Const TF_dbFailOnError As Long = 128


' =============================================================================
'  1) TABELLE LOCALI DEL PROGRAMMA
' =============================================================================

' -----------------------------------------------------------------------------
' AllineaTracciatoFin
'   Chiamata a ogni avvio. Porta le tabelle LOCALI del programma ai valori del
'   tracciato; se sono gia' a posto non scrive niente. Non blocca mai l'avvio:
'   un errore viene segnalato e registrato.
'   Serve su ogni postazione: nelle stampe e nell'esportazione gli atleti sono
'   uniti alla tabella Squalifiche, quindi un codice senza la sua riga farebbe
'   SPARIRE l'atleta.
' -----------------------------------------------------------------------------
Public Sub AllineaTracciatoFin()
    On Error GoTo errore
    AllineaTabellaSqualifiche
    AllineaLivelloGara
    AllineaDescrizioneStampa
    Exit Sub
errore:
    GestisciErrore "modTracciatoFin.AllineaTracciatoFin"
End Sub

' Righe della tabella Squalifiche: codice, lettera FIN, descrizione (stampe e
' risultati online). La lettera e' sempre allineata; la descrizione solo dove
' la Rev. 6 l'ha cambiata (ultimo parametro True), le altre restano com'erano.
Private Sub AllineaTabellaSqualifiche()
    Dim rs As Object
    Set rs = CurrentDb.OpenRecordset("SELECT CodiceSqualifica, Sigla, Squalifica FROM Squalifiche", TF_dbOpenDynaset)
    AllineaRiga rs, SQ_FALSA_PARTENZA, "F", "Falsa partenza", True
    AllineaRiga rs, 2, "V", "Virata irregolare", False
    AllineaRiga rs, SQ_CAMBIO_ANTICIPATO, "C", "Cambio anticipato", False
    AllineaRiga rs, 4, "N", "Nuotata irregolare", False
    AllineaRiga rs, 5, "A", "Arrivo irregolare", False
    AllineaRiga rs, 6, "R", "Nuotata e arrivo irregolare", False
    AllineaRiga rs, SQ_INDISCIPLINA, "D", "Infrazione disciplinare", False
    AllineaRiga rs, SQ_PLURIMA, "P", "Infrazione plurima", True
    AllineaRiga rs, SQ_RITIRATO, "T", "Ritirato", True
    rs.Close
End Sub

Private Sub AllineaRiga(ByVal rs As Object, ByVal Codice As Long, ByVal lettera As String, _
                        ByVal Testo As String, ByVal anchePerDescrizione As Boolean)
    rs.FindFirst "CodiceSqualifica = " & Codice
    If rs.NoMatch Then
        rs.AddNew
        rs.Fields("CodiceSqualifica").Value = Codice
        rs.Fields("Sigla").Value = lettera
        rs.Fields("Squalifica").Value = Testo
        rs.Update
    ElseIf StrComp(Nz(rs.Fields("Sigla").Value, ""), lettera, vbBinaryCompare) <> 0 _
           Or (anchePerDescrizione And StrComp(Nz(rs.Fields("Squalifica").Value, ""), Testo, vbBinaryCompare) <> 0) Then
        rs.Edit
        rs.Fields("Sigla").Value = lettera
        If anchePerDescrizione Then rs.Fields("Squalifica").Value = Testo
        rs.Update
    End If
End Sub

' Il tracciato prevede livelli di gara di due lettere (FA, FB): il campo della
' tabella di appoggio dell'esportazione ne teneva una sola.
Private Sub AllineaLivelloGara()
    Dim db As Object
    Set db = CurrentDb
    If db.TableDefs("EsportazioneCsv").Fields("Livello_gara").Size < 2 Then
        db.Execute "ALTER TABLE [EsportazioneCsv] ALTER COLUMN [Livello_gara] TEXT(2)", TF_dbFailOnError
    End If
End Sub

' La tabella di appoggio delle stampe teneva 50 caratteri per la squalifica: con
' la precisazione dell'operatore (modNotaSqualifica, fino a 60) non bastano e la
' riga dell'atleta verrebbe rifiutata.
Private Sub AllineaDescrizioneStampa()
    Dim db As Object
    Set db = CurrentDb
    If db.TableDefs("AppoggioStampaRisultati").Fields("DescSqualifica").Size < 150 Then
        db.Execute "ALTER TABLE [AppoggioStampaRisultati] ALTER COLUMN [DescSqualifica] TEXT(150)", TF_dbFailOnError
    End If
End Sub


' =============================================================================
'  2) ARCHIVI (backend)
' =============================================================================

' -----------------------------------------------------------------------------
' ConvertiRitirati
'   Archivio gia' aperto in scrittura (db): i vecchi ritirati diventano
'   squalificati con codice 9, nelle gare individuali e nelle staffette.
'   vecchioCodice = EsitoGara del ritirato nel programma (4 DBMaster, 5
'   DBMeeting). Restituisce il numero di righe convertite. Ripeterla non fa
'   danni: dopo la prima volta non trova piu' niente.
' -----------------------------------------------------------------------------
Public Function ConvertiRitirati(ByVal db As Object, ByVal vecchioCodice As Long) As Long
    Dim td As Object
    For Each td In db.TableDefs
        ' solo le tabelle che stanno davvero in questo archivio
        If Len(td.Connect) = 0 Then
            If StrComp(td.Name, "MeetingIscrizioni", vbTextCompare) = 0 Or StrComp(td.Name, "Staffette", vbTextCompare) = 0 Then
                db.Execute "UPDATE [" & td.Name & "] SET EsitoGara = " & ESITO_SQUALIFICATO_TF & ", CodiceSqualifica = " & SQ_RITIRATO & _
                           " WHERE EsitoGara = " & vecchioCodice, TF_dbFailOnError
                ConvertiRitirati = ConvertiRitirati + db.RecordsAffected
            End If
        End If
    Next td
End Function


' =============================================================================
'  3) MASCHERA PER BATTERIA
' =============================================================================

' Voci dell'elenco a discesa Esito: codice;testo. Le squalifiche sono "S" piu'
' il codice. Il ritirato sta in alto perche' e' frequente (tasto R). Il cambio
' anticipato (3) manca perche' riguarda solo le staffette.
Public Function ElencoEsitiBatteria() As String
    ElencoEsitiBatteria = "I;Da inserire;V;Valida;A;Assente;" & _
        "S9;Sq. ritirato;S1;Sq. falsa partenza;S2;Sq. virata irreg.;S4;Sq. nuotata irreg.;" & _
        "S5;Sq. arrivo irreg.;S6;Sq. nuot. e arrivo;S8;Sq. infraz. plurima;S7;Sq. indisciplina"
End Function


' =============================================================================
'  4) MASCHERA DELLE STAFFETTE (StaffetteRisultati)
'     frm = la maschera; primoAutomatico = variabile della maschera, True se la
'     casella Sq. del primo atleta e' stata spuntata dal programma.
' =============================================================================

' True se risulta squalificato solo il primo atleta per falsa partenza: e' la
' proposta del programma e puo' essere tolta se l'infrazione e' di un altro.
Public Function SoloPrimoSqualificato(ByVal frm As Object) As Boolean
    SoloPrimoSqualificato = (Nz(frm!EsitoGara, 0) = ESITO_SQUALIFICATO_TF _
        And Nz(frm!Squalifica, 0) = SQ_FALSA_PARTENZA And Nz(frm!SqualificaAtleta1, False) _
        And Not Nz(frm!SqualificaAtleta2, False) And Not Nz(frm!SqualificaAtleta3, False) _
        And Not Nz(frm!SqualificaAtleta4, False))
End Function

' -----------------------------------------------------------------------------
' AllineaStaffettisti
'   Dopo una scelta di esito o di squalifica sistema le caselle Sq. dei quattro
'   atleti, da cui dipende lo Status di ogni frazione nel file FIN:
'   - staffetta non squalificata: tutte vuote;
'   - falsa partenza: e' sempre del primo atleta, quindi viene proposto;
'   - ogni altro tipo: la proposta si toglie, altrimenti il primo atleta
'     perderebbe un tempo valido. L'atleta colpevole lo indica l'operatore.
' -----------------------------------------------------------------------------
Public Sub AllineaStaffettisti(ByVal frm As Object, ByRef primoAutomatico As Boolean)
    Dim n As Long, qualcuno As Boolean
    For n = 1 To 4
        If Nz(frm("SqualificaAtleta" & n).Value, False) Then qualcuno = True
    Next n
    If Nz(frm!EsitoGara, 0) <> ESITO_SQUALIFICATO_TF Then
        For n = 1 To 4
            If Nz(frm("SqualificaAtleta" & n).Value, False) Then frm("SqualificaAtleta" & n).Value = False
        Next n
        primoAutomatico = False
    ElseIf Nz(frm!Squalifica, 0) = SQ_FALSA_PARTENZA Then
        If Not qualcuno Then
            frm!SqualificaAtleta1 = True
            primoAutomatico = True
        End If
    ElseIf primoAutomatico Then
        frm!SqualificaAtleta1 = False
        primoAutomatico = False
    End If
End Sub

' L'operatore ha toccato la casella Sq. dell'atleta n: se ha indicato il
' secondo, il terzo o il quarto, la proposta sul primo non vale piu'.
Public Sub StaffettistaScelto(ByVal frm As Object, ByVal n As Long, ByRef primoAutomatico As Boolean)
    If n > 1 And primoAutomatico And Nz(frm("SqualificaAtleta" & n).Value, False) Then frm!SqualificaAtleta1 = False
    primoAutomatico = False
End Sub

' La staffetta ha un tempo: se non e' squalificata, o se risultava ritirata,
' diventa valida. Le altre squalifiche restano, con il loro tempo.
Public Sub StaffettaConTempo(ByVal frm As Object, ByRef primoAutomatico As Boolean)
    If Nz(frm!EsitoGara, 0) = ESITO_SQUALIFICATO_TF And Nz(frm!Squalifica, 0) <> SQ_RITIRATO Then Exit Sub
    If Nz(frm!EsitoGara, 0) <> ESITO_VALIDO_TF Then frm!EsitoGara = ESITO_VALIDO_TF
    If Nz(frm!Squalifica, 0) <> 0 Then frm!Squalifica = 0
    AllineaStaffettisti frm, primoAutomatico
End Sub

' -----------------------------------------------------------------------------
' SqualificaStaffettaScelta
'   Da Squalifica_AfterUpdate. Il ritirato toglie il tempo della staffetta: se
'   c'e' chiede conferma. False = l'operatore ha rinunciato e il tipo torna
'   quello di prima; True = la maschera deve applicare la squalifica.
' -----------------------------------------------------------------------------
Public Function SqualificaStaffettaScelta(ByVal frm As Object) As Boolean
    Dim Precedente As Long
    If Nz(frm!Squalifica, 0) = 0 Then Exit Function
    If frm!Squalifica = SQ_RITIRATO And Nz(frm!TempoStaffetta, 0) > 0 Then
        If MsgBox("La staffetta ha un tempo: segnandola ritirata il tempo viene tolto." & vbCrLf & vbCrLf & _
                  "Confermi?", vbExclamation + vbYesNo + vbDefaultButton2, "Staffetta ritirata") = vbNo Then
            If Nz(frm!EsitoGara, 0) = ESITO_SQUALIFICATO_TF Then
                Precedente = Nz(frm!Squalifica.OldValue, 0)
                If Precedente = 0 Or Precedente = SQ_RITIRATO Then Precedente = SQ_FALSA_PARTENZA
            End If
            frm!Squalifica = Precedente
            Exit Function
        End If
    End If
    SqualificaStaffettaScelta = True
End Function

' -----------------------------------------------------------------------------
' AvvisaStaffettistaMancante
'   Da Form_BeforeUpdate (usa OldValue). Se la squalifica e' appena stata
'   inserita o cambiata e nessun atleta e' indicato, avvisa: nel file FIN tutte
'   le frazioni risulterebbero regolari. Non blocca il salvataggio.
'   Esclusi: falsa partenza (c'e' la proposta), indisciplina e ritirato.
' -----------------------------------------------------------------------------
Public Sub AvvisaStaffettistaMancante(ByVal frm As Object)
    Dim n As Long
    If Nz(frm!EsitoGara, 0) <> ESITO_SQUALIFICATO_TF Then Exit Sub
    Select Case Nz(frm!Squalifica, 0)
        Case 0, SQ_FALSA_PARTENZA, SQ_INDISCIPLINA, SQ_RITIRATO: Exit Sub
    End Select
    If Nz(frm!EsitoGara.OldValue, 0) = ESITO_SQUALIFICATO_TF _
       And Nz(frm!Squalifica.OldValue, 0) = Nz(frm!Squalifica, 0) Then Exit Sub
    For n = 1 To 4
        If Nz(frm("SqualificaAtleta" & n).Value, False) Then Exit Sub
    Next n
    MsgBox "Staffetta squalificata senza indicare l'atleta: spuntare la casella Sq. accanto al nome di chi ha commesso l'infrazione." & _
           vbCrLf & vbCrLf & "La staffetta viene salvata lo stesso.", vbInformation, "Atleta squalificato"
End Sub

' =============================================================================
'  5) DESCRIZIONE DELLA SQUALIFICA IN STAMPE, FILE E PUBBLICAZIONE WEB
' =============================================================================

' -----------------------------------------------------------------------------
' DescrizioneSqualifica
'   Testo della tabella Squalifiche ("Ritirato", "Virata irregolare"...) da
'   mostrare al posto del generico "Squalificato". E' l'unico punto del
'   programma che lo decide: lo usano le query dei risultati (campo
'   TempoGaraTxt) e modPubblicazioneWeb. Per cambiare un testo basta la riga
'   della tabella Squalifiche.
'   altrimenti = testo da usare se la squalifica non ha un codice valido; se e'
'   vuoto anche quello resta "Squalificato".
'   nota = precisazione scritta dall'operatore (MeetingIscrizioni.NotaSqualifica,
'   vedi modNotaSqualifica), aggiunta dopo la descrizione; solo gare individuali.
'   Nelle query si chiama solo per gli squalificati (EsitoGara = 3), quindi la
'   lettura della tabella non rallenta le stampe.
' -----------------------------------------------------------------------------
Public Function DescrizioneSqualifica(ByVal codSq As Variant, ByVal altrimenti As Variant, _
                                      Optional ByVal Nota As Variant = Null) As String
    Dim Testo As String
    On Error Resume Next
    If Nz(codSq, 0) > 0 Then Testo = Trim$(Nz(DLookup("Squalifica", "Squalifiche", "CodiceSqualifica = " & CLng(codSq)), ""))
    If Len(Testo) = 0 Then Testo = Trim$(Nz(altrimenti, ""))
    If Len(Testo) = 0 Then Testo = "Squalificato"
    If Len(Trim$(Nz(Nota, ""))) > 0 Then Testo = Testo & " - " & Trim$(Nota)
    DescrizioneSqualifica = Testo
End Function

' True se il testo della colonna Tempo e' una descrizione (squalifica, assente)
' e non un tempo: i tempi cominciano sempre con una cifra.
Public Function TempoEDescrizione(ByVal Testo As Variant) As Boolean
    Dim t As String
    t = Trim$(Nz(Testo, ""))
    If Len(t) > 0 Then TempoEDescrizione = Not (Left$(t, 1) Like "[0-9]")
End Function

' Colonna Tempo dei file di testo: il tempo si taglia alla larghezza della
' colonna, la descrizione della squalifica si scrive intera.
Public Function TestoColonnaTempo(ByVal Testo As Variant, ByVal larghezza As Long) As String
    If TempoEDescrizione(Testo) Then
        TestoColonnaTempo = Trim$(Testo)
    Else
        TestoColonnaTempo = Left$(Nz(Testo, ""), larghezza)
    End If
End Function

' -----------------------------------------------------------------------------
' AdattaColonnaTempo
'   Da chiamare nell'evento Format della sezione di un report. La colonna Tempo
'   e' larga quanto un tempo: una descrizione verrebbe tagliata. Se il testo e'
'   una descrizione la casella si allarga sopra le colonne dei punti indicate
'   (che si nascondono, a meno che contengano punti) e, se non basta, riduce il
'   carattere. Alla riga successiva tutto torna come nella struttura del report.
'   ctlTempo = casella del tempo; colonnePunti = caselle alla sua destra, in
'   ordine da sinistra. Le misure originali si tengono nel Tag di ctlTempo.
' -----------------------------------------------------------------------------
Public Sub AdattaColonnaTempo(ByVal ctlTempo As Object, ParamArray colonnePunti() As Variant)
    Dim misure As Variant, i As Long, destra As Long, libera As Boolean, Corpo As Long, Testo As String
    On Error GoTo errore
    If Len(ctlTempo.tag & "") = 0 Then ctlTempo.tag = ctlTempo.Width & ";" & ctlTempo.FontSize
    misure = Split(ctlTempo.tag, ";")
    ctlTempo.Width = CLng(misure(0))
    ctlTempo.FontSize = CLng(misure(1))
    For i = LBound(colonnePunti) To UBound(colonnePunti)
        colonnePunti(i).Visible = True
    Next i
    Testo = Trim$(Nz(ctlTempo.Value, ""))
    If Not TempoEDescrizione(Testo) Then Exit Sub

    destra = ctlTempo.Left + CLng(misure(0))
    libera = True
    For i = LBound(colonnePunti) To UBound(colonnePunti)
        ' la prima colonna con dei punti (es. squalifica che ne conserva una
        ' parte) ferma l'allargamento
        If Val(Replace(Nz(colonnePunti(i).Value, ""), ",", ".")) > 0 Then libera = False
        If libera Then
            colonnePunti(i).Visible = False
            destra = colonnePunti(i).Left + colonnePunti(i).Width
        End If
    Next i
    ctlTempo.Width = destra - ctlTempo.Left
    ' larghezza media di un carattere grassetto: circa 11 twip per punto
    Corpo = Int(ctlTempo.Width / (Len(Testo) * 11))
    If Corpo < 6 Then Corpo = 6
    If Corpo < CLng(misure(1)) Then ctlTempo.FontSize = Corpo
    Exit Sub
errore:
    GestisciErrore "modTracciatoFin.AdattaColonnaTempo"
End Sub
