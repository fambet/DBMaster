Attribute VB_Name = "modVisibilitaMenuApplicativo"
Option Compare Database
Option Explicit

' DBNuoto - gestione della visibilita' dei menu legacy
' RichiedeManifestazione e SoloInManutenzione sono regole di tabella.
' Tutte le voci non consentite sono nascoste (non disabilitate).
' Le eccezioni applicative non ancora migrate rimangono in fondo.
' Late binding per DAO e CommandBars.
Private Const NOME_BARRA As String = "Barra menu DBNuoto"
Private Const DB_OPEN_SNAPSHOT As Long = 4
Private Const MSO_POPUP As Long = 10
Private Const MSO_BUTTON As Long = 1

Public Sub AggiornaVisibilitaMenuApplicativo( _
    Optional ByVal forzaManifestazioneChiusa As Boolean = False)

    On Error GoTo GestioneErrore
    Dim manifestazioneAttiva As Boolean
    Dim Comitato As String
    Dim nErr As Long, dErr As String
    Dim fase As String

    fase = "Lettura stato manifestazione"
    manifestazioneAttiva = False
    If Not forzaManifestazioneChiusa Then
        If CurrentProject.AllForms("ImpostaLocalitàMeeting").IsLoaded Then
            manifestazioneAttiva = Not IsNull( _
                Forms("ImpostaLocalitàMeeting").Controls("CercaLocalità").Value)
        End If
    End If

    ' Durante Form_Load la maschera Inizio puo' risultare IsLoaded
    ' pur non essendo ancora accessibile tramite Forms().
    ' 2467 in questa sola lettura non deve interrompere l'avvio.
    fase = "Lettura Comitato da Inizio"
    Comitato = LeggiComitatoInizioSicuro()

    fase = "Regole dinamiche da tabella"

    ' Comprende i popup principali e i sottomenu.
    ApplicaRegoleDinamicheMenuDaTabella manifestazioneAttiva

    ' Eccezioni applicative storiche non riconducibili ai soli
    ' flag manifestazione/manutenzione. Da preservare per ora.
    fase = "Eccezione UISP"
    If Comitato = "UISP" Then
        ImpostaVisibilitaPerPercorso _
            "Importa/EsportaDati|Esporta Dati Fin", False
    End If

    fase = "Eccezioni Anagrafiche e Localita"
    ImpostaVisibilitaPerPercorso _
        "Anagrafiche|Gruppi Categorie", manifestazioneAttiva
    ImpostaVisibilitaPerPercorso _
        "Località|Modifica dettaglio orari", manifestazioneAttiva
    ImpostaVisibilitaPerPercorso _
        "Località|Importa Punti Base Classifica Societa", manifestazioneAttiva
    ImpostaVisibilitaPerPercorso _
        "Località|Reset Punti Base Classifica Societa", manifestazioneAttiva
    ImpostaVisibilitaPerPercorso _
        "Località|Visualizza/Modifica Punti Base", manifestazioneAttiva

    Debug.Print "Visibilita' menu aggiornata. Manifestazione=" & _
                manifestazioneAttiva & " Manutenzione=" & GetAllowBypassKey()
    Exit Sub

GestioneErrore:
    nErr = Err.Number: dErr = Err.Description
    Debug.Print "ERRORE visibilita' in [" & fase & "]: " & nErr & " - " & dErr
    ' Fondamentale: il chiamante deve sapere che l'operazione e' fallita.
    Err.Raise nErr, "AggiornaVisibilitaMenuApplicativo", "Fase: " & fase & " - " & dErr
End Sub


' La fase Load di Inizio precede l'accessibilita' completa dei controlli.
' Ignora SOLO l'errore 2467 della lettura non ancora disponibile.
Private Function LeggiComitatoInizioSicuro() As String
    On Error GoTo ErroreLettura
    If CurrentProject.AllForms("Inizio").IsLoaded Then
        LeggiComitatoInizioSicuro = UCase$(Trim$(CStr(Nz( _
            Forms("Inizio").Controls("Comitato").Value, ""))))
    End If
    Exit Function
ErroreLettura:
    If Err.Number = 2467 Then
        Err.Clear
        LeggiComitatoInizioSicuro = ""
        Exit Function
    End If
    Err.Raise Err.Number, "LeggiComitatoInizioSicuro", Err.Description
End Function

Public Sub ApplicaRegoleDinamicheMenuDaTabella( _
    ByVal manifestazioneAttiva As Boolean)

    On Error GoTo GestioneErrore
    Dim rs As Object, barra As Object, ctl As Object
    Dim controlli As Collection, statiNuovi As Collection, statiPrima As Collection
    Dim i As Long, j As Long, applicati As Long
    Dim tag As String, Id As Long, Tipo As Long
    Dim visibile As Boolean, manutenzioneAttiva As Boolean
    Dim nErr As Long, dErr As String

    Set controlli = New Collection
    Set statiNuovi = New Collection
    Set statiPrima = New Collection
    Set barra = Application.CommandBars(NOME_BARRA)
    manutenzioneAttiva = GetAllowBypassKey()

    Set rs = CurrentDb.OpenRecordset( _
        "SELECT ID, TagNuovo, TipoControlloCodice, " & _
        "RichiedeManifestazione, SoloInManutenzione " & _
        "FROM TabMenuLegacyConfig " & _
        "WHERE (RichiedeManifestazione=True OR SoloInManutenzione=True) " & _
        "AND (StatoVoce Is Null OR StatoVoce <> 'DISMESSA') " & _
        "ORDER BY ID", DB_OPEN_SNAPSHOT)

    ' Fase A: risolve e verifica tutti i Tag, prima di cambiare nulla.
    Do Until rs.EOF
        Id = CLng(rs.Fields("ID").Value)
        tag = Trim$(CStr(Nz(rs.Fields("TagNuovo").Value, "")))
        If Len(tag) = 0 Then Err.Raise vbObjectError + 7301, , _
            "TagNuovo mancante, ID=" & Id

        Set ctl = TrovaUnicoControlloPerTag(barra.Controls, tag)
        If ctl Is Nothing Then Err.Raise vbObjectError + 7302, , _
            "Tag non trovato, ID=" & Id & ", Tag=" & tag

        Tipo = CLng(Nz(rs.Fields("TipoControlloCodice").Value, 0))
        If Tipo <> MSO_BUTTON And Tipo <> MSO_POPUP Then _
            Err.Raise vbObjectError + 7303, , "Tipo non supportato, ID=" & Id
        If CLng(ctl.Type) <> Tipo Then Err.Raise vbObjectError + 7304, , _
            "Tipo differente, ID=" & Id

        For j = 1 To controlli.Count
            If ctl Is controlli(j) Then Err.Raise vbObjectError + 7305, , _
                "Un controllo corrisponde a piu' record. ID=" & Id
        Next j

        visibile = True
        If CBool(Nz(rs.Fields("RichiedeManifestazione").Value, False)) Then _
            visibile = visibile And manifestazioneAttiva
        If CBool(Nz(rs.Fields("SoloInManutenzione").Value, False)) Then _
            visibile = visibile And manutenzioneAttiva

        controlli.Add ctl
        statiNuovi.Add visibile
        statiPrima.Add CBool(ctl.Visible)
        rs.MoveNext
    Loop
    rs.Close
    Set rs = Nothing

    ' Fase B: applica; ripristina la visibilita' su errore.
    For i = 1 To controlli.Count
        Set ctl = controlli(i)
        If CBool(ctl.Visible) <> CBool(statiNuovi(i)) Then _
            ctl.Visible = CBool(statiNuovi(i))
        applicati = i
    Next i
    Debug.Print "Regole dinamiche da tabella, voci elaborate: " & applicati
    Exit Sub

GestioneErrore:
    nErr = Err.Number: dErr = Err.Description
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close
    For i = 1 To applicati
        Set ctl = controlli(i)
        ctl.Visible = CBool(statiPrima(i))
    Next i
    On Error GoTo 0
    Err.Raise nErr, "ApplicaRegoleDinamicheMenuDaTabella", dErr
End Sub

' Compatibilita' con l'eventuale chiamata pubblica storica.
Public Sub ApplicaVisibilitaManifestazioneDaTabella( _
    ByVal manifestazioneAttiva As Boolean)
    ApplicaRegoleDinamicheMenuDaTabella manifestazioneAttiva
End Sub

Private Function TrovaUnicoControlloPerTag( _
    ByVal controlli As Object, ByVal tagCercato As String) As Object
    Dim trovato As Object, n As Long
    CercaTagRicorsivoVisibilita controlli, tagCercato, trovato, n
    If n <> 1 Then Err.Raise vbObjectError + 7306, , _
        "Il Tag '" & tagCercato & "' compare " & n & " volte nella barra."
    Set TrovaUnicoControlloPerTag = trovato
End Function

Private Sub CercaTagRicorsivoVisibilita( _
    ByVal controlli As Object, ByVal tagCercato As String, _
    ByRef trovato As Object, ByRef n As Long)
    Dim ctl As Object
    For Each ctl In controlli
        If StrComp(CStr(Nz(ctl.tag, "")), tagCercato, vbTextCompare) = 0 Then
            n = n + 1
            Set trovato = ctl
        End If
        If CLng(ctl.Type) = MSO_POPUP Then _
            CercaTagRicorsivoVisibilita ctl.Controls, tagCercato, trovato, n
    Next ctl
End Sub

' Restano solo le eccezioni applicative storiche.
Private Sub ImpostaVisibilitaPerPercorso( _
    ByVal Percorso As String, ByVal visibile As Boolean)
    On Error GoTo GestioneErrore
    Dim cb As Object, controlli As Object, ctl As Object, candidato As Object
    Dim parti() As String, i As Long, n As Long
    Set cb = Application.CommandBars(NOME_BARRA)
    Set controlli = cb.Controls
    parti = Split(Percorso, "|")
    For i = LBound(parti) To UBound(parti)
        Set candidato = Nothing: n = 0
        For Each ctl In controlli
            If NormalizzaCaptionMenu(CStr(ctl.Caption)) = _
               NormalizzaCaptionMenu(parti(i)) Then
                If i = UBound(parti) Or CLng(ctl.Type) = MSO_POPUP Then
                    n = n + 1
                    Set candidato = ctl
                End If
            End If
        Next ctl
        If n <> 1 Then Err.Raise vbObjectError + 7310, , _
            "Percorso mancante o ambiguo: " & Percorso
        If i < UBound(parti) Then Set controlli = candidato.Controls
    Next i
    If CBool(candidato.Visible) <> visibile Then candidato.Visible = visibile
    Exit Sub
GestioneErrore:
    Err.Raise Err.Number, "ImpostaVisibilitaPerPercorso", Err.Description
End Sub

Private Function NormalizzaCaptionMenu(ByVal testo As String) As String
    testo = Replace(testo, "&", "")
    testo = Replace(testo, "...", "")
    NormalizzaCaptionMenu = UCase$(Trim$(testo))
End Function
