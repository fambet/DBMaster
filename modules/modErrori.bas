Attribute VB_Name = "modErrori"
Option Compare Database
Option Explicit
' =============================================================================
' modErrori
'
' SCOPO
'   Rete di protezione comune a tutto l'applicativo:
'   - GestisciErrore: da chiamare nei rami di errore. Scrive il registro,
'     rimette a posto avvisi, schermo e clessidra, mostra il messaggio.
'   - RipristinaAmbiente: riattiva avvisi (SetWarnings), schermo (Echo) e
'     toglie la clessidra. Si puo' chiamare anche da sola.
'   - EseguiQuery: sostituisce DoCmd.OpenQuery per le query di comando.
'     Risolve i parametri [Forms]!... come faceva OpenQuery, esegue la query
'     e scrive nel registro quante righe ha toccato.
'   - RegistraEvento: scrive una riga nel registro.
'
' REGISTRO
'   File di testo mensile nella cartella Log accanto al database:
'   <cartella del database>\Log\Registro_AAAAMM.txt
'   (C:\Master\Log per DBMaster e DBCrono, C:\DBMeeting\Log per DBMeeting)
'   Una riga per evento: data/ora | procedura | messaggio.
'
' MODALITA' DI EseguiQuery
'   Tollerante (predefinita): stesso comportamento di prima. Le righe che
'     violano chiavi o regole vengono saltate in silenzio come con
'     SetWarnings False, ma il numero di righe toccate finisce nel registro.
'   Rigorosa (rigorosa:=True): usa dbFailOnError. Se anche una sola riga
'     fallisce la query si ferma, nessuna riga viene scritta e si genera un
'     errore. Da attivare query per query dopo aver letto il registro.
'
' Solo late binding: nessun riferimento a librerie. La costante DAO usata e'
' privata qui dentro, cosi' il modulo non dipende da altri moduli.
'
' MODULO COMUNE: file identico in DBMaster, DBMeeting e DBCrono. Una
' correzione fatta in un programma va copiata uguale negli altri due.
'
' REGISTRO MODIFICHE
'   16/12/2026  Prima versione (fase 2 della revisione).
'   17/12/2026  Costante REGISTRA_QUERY; primo uso in risultati e importazione iscrizioni.
'   17/12/2026  Portato in DBMeeting; costante ERR_dbFailOnError privata.
'   18/12/2026  Reso identico nei tre programmi (anche DBMaster usa la
'               costante privata); usato anche in DBCrono.
' =============================================================================

' REGOLABILE: True mostra il messaggio all'utente, False scrive solo nel registro.
Public Const MOSTRA_ERRORI As Boolean = True

' REGOLABILE: True scrive nel registro ogni query eseguita con EseguiQuery
' (nome e righe toccate). Utile nel periodo di prova; False per un registro
' piu' leggero (gli errori vengono registrati comunque).
Public Const REGISTRA_QUERY As Boolean = True

' Tipi di QueryDef (valori DAO, qui come costanti per il late binding).
Private Const QRY_SELEZIONE As Long = 0
Private Const QRY_ELIMINAZIONE As Long = 32
Private Const QRY_AGGIORNAMENTO As Long = 48
Private Const QRY_ACCODAMENTO As Long = 64
Private Const QRY_CREAZIONE_TABELLA As Long = 80
' dbFailOnError (valore DAO), privata per non dipendere da altri moduli.
Private Const ERR_dbFailOnError As Long = 128

' -----------------------------------------------------------------------------
' GestisciErrore
'   Uso tipico in fondo a una procedura:
'       errore:
'           GestisciErrore "NomeProcedura"
'           Resume uscita
'   Legge Err.Number / Err.Description correnti, quindi va chiamata
'   come prima istruzione del ramo di errore.
' -----------------------------------------------------------------------------
Public Sub GestisciErrore(ByVal procedura As String, Optional ByVal nota As String = "")
    Dim Numero As Long, Descrizione As String, testo As String
    Numero = Err.Number
    Descrizione = Err.Description
    RipristinaAmbiente
    testo = "Errore " & Numero & ": " & Descrizione
    If Len(nota) > 0 Then testo = testo & " | " & nota
    RegistraEvento procedura, testo
    If MOSTRA_ERRORI Then
        MsgBox "Si e' verificato un errore in " & procedura & "." & vbCrLf & vbCrLf & _
               Descrizione & " (" & Numero & ")", vbExclamation, "Errore"
    End If
End Sub

' -----------------------------------------------------------------------------
' RipristinaAmbiente: riporta Access allo stato normale dopo un errore.
' -----------------------------------------------------------------------------
Public Sub RipristinaAmbiente()
    On Error Resume Next
    DoCmd.SetWarnings True
    DoCmd.Echo True
    DoCmd.Hourglass False
    Application.Echo True
    On Error GoTo 0
End Sub

' -----------------------------------------------------------------------------
' RegistraEvento: aggiunge una riga al registro mensile. Non genera mai errori.
' -----------------------------------------------------------------------------
Public Sub RegistraEvento(ByVal procedura As String, ByVal Messaggio As String)
    Dim cartella As String, canale As Integer
    On Error GoTo Fine
    cartella = CurrentProject.path & "\Log"
    If Len(Dir(cartella, vbDirectory)) = 0 Then MkDir cartella
    canale = FreeFile
    Open cartella & "\Registro_" & Format$(Date, "yyyymm") & ".txt" For Append As #canale
    Print #canale, Format$(Now, "yyyy-mm-dd hh:nn:ss") & " | " & procedura & " | " & _
                   Replace(Replace(Messaggio, vbCr, " "), vbLf, " ")
    Close #canale
Fine:
End Sub

' -----------------------------------------------------------------------------
' EseguiQuery
'   Sostituto di  DoCmd.OpenQuery "NomeQuery"  per le query salvate.
'   - query di comando (accodamento, aggiornamento, eliminazione): eseguita
'     con i parametri [Forms]!... risolti; restituisce le righe toccate;
'   - query di creazione tabella e query di selezione: passate a
'     DoCmd.OpenQuery come prima (la creazione tabella sostituisce da sola
'     la tabella esistente, cosa che Execute non fa).
'   Restituisce -1 quando il numero di righe non e' disponibile.
' -----------------------------------------------------------------------------
Public Function EseguiQuery(ByVal nomeQuery As String, Optional ByVal rigorosa As Boolean = False) As Long
    Dim db As Object, qdf As Object
    Dim Tipo As Long

    Set db = CurrentDb
    Set qdf = db.QueryDefs(nomeQuery)
    Tipo = qdf.Type

    Select Case Tipo
        Case QRY_ELIMINAZIONE, QRY_AGGIORNAMENTO, QRY_ACCODAMENTO
            If Not RisolviParametri(qdf) Then
                ' Parametro non risolvibile (non e' un riferimento a maschera):
                ' si lascia fare ad Access come prima, che lo chiede all'utente.
                qdf.Close
                DoCmd.SetWarnings False
                DoCmd.OpenQuery nomeQuery
                EseguiQuery = -1
                Exit Function
            End If
            If rigorosa Then
                qdf.Execute ERR_dbFailOnError
            Else
                qdf.Execute
            End If
            EseguiQuery = qdf.RecordsAffected
            If REGISTRA_QUERY Then RegistraEvento "EseguiQuery", nomeQuery & ": " & EseguiQuery & " righe" & IIf(rigorosa, " (rigorosa)", "")
        Case Else
            ' Creazione tabella, selezione, unione, pass-through: come prima.
            ' Gli avvisi restano spenti come con il codice precedente: li
            ' riaccende chi chiama (o RipristinaAmbiente in caso di errore).
            DoCmd.SetWarnings False
            DoCmd.OpenQuery nomeQuery
            EseguiQuery = -1
            If REGISTRA_QUERY And Tipo = QRY_CREAZIONE_TABELLA Then RegistraEvento "EseguiQuery", nomeQuery & ": tabella ricreata"
    End Select
    qdf.Close
End Function

' Assegna ai parametri della query il valore dei controlli a cui fanno
' riferimento ([Forms]!Maschera!Controllo). False se uno non si risolve.
Private Function RisolviParametri(ByVal qdf As Object) As Boolean
    Dim prm As Object
    On Error GoTo nonRisolto
    For Each prm In qdf.Parameters
        prm.Value = Eval(prm.Name)
    Next
    RisolviParametri = True
    Exit Function
nonRisolto:
    RisolviParametri = False
End Function
