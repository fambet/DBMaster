Attribute VB_Name = "modClassificaDuePunteggi"
Option Compare Database
Option Explicit

Private Const SnapshotDAO As Long = 4
Private Const Excel97 As Long = 56
Private Const CartellaSingoloFoglio As Long = -4167
Private Const AllineamentoCentro As Long = -4108
Private Const AllineamentoSinistra As Long = -4131
Private Const TitoloFoglio As String = _
    "CLASSIFICA INDIVIDUALE ASSOLUTA DATA DALLA SOMMA DEI DUE MIGLIORI PUNTEGGI TABELLARI"
Private Const Titolo As String = "Classifica assoluta - due migliori punteggi tabellari"

Public Function ClassificaDuePunteggiTab(Optional ByVal massimoAtleti As Variant) As Boolean
    Dim db As Object, rs As Object, fs As Object, excel As Object, libro As Object, foglio As Object
    Dim femmine As Collection, maschi As Collection, Ordinamento As Object
    Dim idLocalita As Long, nomeLocalita As String, fase As String
    Dim cartella As String, nomeBase As String, Denominazione As String
    Dim destinazione As String, temporaneo As String, Numero As Long
    Dim dettaglio As String, testoLimite As String, limite As Long

    On Error GoTo Fallita
    fase = "Selezione della manifestazione"
    If CurrentProject.AllForms("ImpostaLocalitàMeeting").IsLoaded Then
        idLocalita = Nz(Forms("ImpostaLocalitàMeeting").Controls("CercaLocalità").Value, 0)
    End If
    If idLocalita <= 0 Then
        MsgBox "Selezionare una manifestazione.", vbInformation, Titolo
        Exit Function
    End If

    fase = "Selezione del numero massimo di atleti"
    If IsMissing(massimoAtleti) Then
        testoLimite = Trim$(InputBox("Quanti atleti vuoi esportare per ciascuna graduatoria?", Titolo, "5"))
        If Len(testoLimite) = 0 Then Exit Function
    Else
        testoLimite = Trim$(CStr(Nz(massimoAtleti, "")))
    End If
    If Len(testoLimite) = 0 Or Len(testoLimite) > 5 Or testoLimite Like "*[!0-9]*" Then
        MsgBox "Indicare un numero intero positivo di atleti per graduatoria.", vbExclamation, Titolo
        Exit Function
    End If
    limite = CLng(testoLimite)
    If limite < 1 Or limite > 65532 Then
        MsgBox "Indicare un numero di atleti compreso tra 1 e 65.532.", vbExclamation, Titolo
        Exit Function
    End If

    fase = "Lettura dei risultati individuali"
    Set db = CurrentDb
    Set rs = db.OpenRecordset("SELECT [Località], [Descrizione] FROM [Località] WHERE [IdLocalità]=" & _
        idLocalita, SnapshotDAO)
    If rs.EOF Then Err.Raise vbObjectError + 2541, , "Manifestazione non trovata."
    nomeLocalita = CStr(Nz(rs.Fields("Località").Value, ""))
    Denominazione = DenominazioneManifestazione(Nz(rs.Fields("Descrizione").Value, ""), nomeLocalita)
    rs.Close

    Set femmine = New Collection
    Set maschi = New Collection
    Set rs = db.OpenRecordset(SqlRisultati(idLocalita), SnapshotDAO)
    LeggiClassifiche rs, femmine, maschi
    rs.Close
    Set rs = Nothing

    If femmine.Count + maschi.Count = 0 Then
        MsgBox "Nessun atleta Master ha disputato almeno due gare valide con punteggio tabellare positivo.", _
            vbInformation, Titolo
        Exit Function
    End If

    fase = "Preparazione della cartella di esportazione"
    Set fs = CreateObject("Scripting.FileSystemObject")
    cartella = fs.BuildPath(CurrentProject.path, "AppoggioFile")
    If Not fs.FolderExists(cartella) Then fs.CreateFolder cartella
    nomeBase = NomeFileManifestazione(nomeLocalita, idLocalita) & "_DueMiglioriPuntiTab"
    destinazione = fs.BuildPath(cartella, nomeBase & ".xls")
    Numero = 1
    Do While fs.FileExists(destinazione)
        Numero = Numero + 1
        destinazione = fs.BuildPath(cartella, nomeBase & "_" & Numero & ".xls")
    Loop
    temporaneo = fs.BuildPath(cartella, fs.GetTempName & ".xls")

    fase = "Preparazione delle classifiche in Excel"
    Set excel = CreateObject("Excel.Application")
    excel.DisplayAlerts = False
    excel.EnableEvents = False
    Set libro = excel.Workbooks.Add(CartellaSingoloFoglio)
    Set foglio = libro.Worksheets(1)
    foglio.Name = "Classifica"
    Set Ordinamento = libro.Worksheets.Add(, foglio)
    Set femmine = SelezionaPrimi(Ordinamento, femmine, limite)
    Set maschi = SelezionaPrimi(Ordinamento, maschi, limite)
    Ordinamento.Delete
    ScriviFoglio foglio, Denominazione, femmine, maschi

    fase = "Salvataggio della classifica"
    libro.SaveAs temporaneo, Excel97
    libro.Close False
    Set libro = Nothing
    excel.Quit
    Set excel = Nothing
    fs.MoveFile temporaneo, destinazione
    ClassificaDuePunteggiTab = True

    fase = "Apertura del file già salvato:" & vbCrLf & destinazione
    MyShell Chr$(34) & destinazione & Chr$(34), 1, False
    Exit Function

Fallita:
    dettaglio = Err.Description
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close
    If Not libro Is Nothing Then libro.Close False
    If Not excel Is Nothing Then excel.Quit
    If Len(temporaneo) > 0 Then
        If fs.FileExists(temporaneo) Then fs.DeleteFile temporaneo
    End If
    On Error GoTo 0
    MsgBox fase & vbCrLf & dettaglio, vbExclamation, Titolo
End Function

Private Function SqlRisultati(ByVal idLocalita As Long) As String
    SqlRisultati = _
        "SELECT a.[CodiceAtleta], a.[Atleta], a.[Sesso], s.[Società], " & _
        "g.[IdGara], i.[PuntiTab], i.[IdGaraLocalità] " & _
        "FROM ([Società] AS s INNER JOIN [MeetingAtleti] AS a " & _
        "ON s.[CodSocietà]=a.[CodSocietà]) " & _
        "INNER JOIN (([GareLocalità] AS g INNER JOIN [MeetingIscrizioni] AS i " & _
        "ON g.[IdGaraLocalità]=i.[IdGaraLocalità]) INNER JOIN [MeetingIscritti] AS m " & _
        "ON (i.[CodiceAtleta]=m.[CodiceAtleta]) AND (i.[IdLocalità]=m.[IdLocalità])) " & _
        "ON a.[CodiceAtleta]=i.[CodiceAtleta] " & _
        "WHERE g.[IdLocalità]=" & idLocalita & " AND i.[IdLocalità]=" & idLocalita & _
        " AND a.[TipoAtleta]='M' AND a.[Sesso] IN ('F','M')" & _
        " AND i.[EsitoGara]=1 AND i.[GaraValida]=True AND m.[FuoriGara]=False" & _
        " AND i.[PuntiTab]>0 AND g.[IdGara] Is Not Null" & _
        " ORDER BY a.[CodiceAtleta], i.[PuntiTab] DESC, i.[IdGaraLocalità];"
End Function

Private Sub LeggiClassifiche(ByVal rs As Object, ByVal femmine As Collection, _
        ByVal maschi As Collection)
    Dim Codice As String, Atleta As String, Sesso As String, Societa As String
    Dim garaUno As String, garaDue As String, idPrimaGara As Long
    Dim puntiUno As Currency, puntiDue As Currency, prese As Long
    Dim riga As Variant

    Do Until rs.EOF
        Codice = CStr(rs.Fields("CodiceAtleta").Value)
        Atleta = Nz(rs.Fields("Atleta").Value, "")
        Sesso = rs.Fields("Sesso").Value
        Societa = Nz(rs.Fields("Società").Value, "")
        prese = 0
        Do While CStr(rs.Fields("CodiceAtleta").Value) = Codice
            ' PuntiTab e' un Single salvato dall'applicativo a due decimali.
            If prese = 0 Then
                garaUno = rs.Fields("IdGara").Value
                puntiUno = CCur(Round(CDbl(rs.Fields("PuntiTab").Value), 2))
                idPrimaGara = rs.Fields("IdGaraLocalità").Value
                prese = 1
            ElseIf prese = 1 And rs.Fields("IdGaraLocalità").Value <> idPrimaGara Then
                garaDue = rs.Fields("IdGara").Value
                puntiDue = CCur(Round(CDbl(rs.Fields("PuntiTab").Value), 2))
                prese = 2
            End If
            rs.MoveNext
            If rs.EOF Then Exit Do
        Loop
        If prese = 2 Then
            riga = Array(Sesso, Societa, Atleta, puntiUno + puntiDue, garaUno, puntiUno, garaDue, puntiDue)
            If Sesso = "F" Then
                femmine.Add riga
            Else
                maschi.Add riga
            End If
        End If
    Loop
End Sub

Private Function SelezionaPrimi(ByVal foglio As Object, ByVal classifica As Collection, _
        ByVal limite As Long) As Collection
    Dim selezionati As New Collection, area As Object
    Dim indici() As Variant, Ordine As Variant, riga As Variant
    Dim quanti As Long, i As Long

    Set SelezionaPrimi = selezionati
    If classifica.Count = 0 Then Exit Function
    If classifica.Count = 1 Then
        selezionati.Add classifica(1)
        Exit Function
    End If
    If classifica.Count > foglio.Rows.Count Then
        Err.Raise vbObjectError + 2544, , "Troppi atleti per l'ordinamento in Excel."
    End If

    ReDim indici(1 To classifica.Count, 1 To 4)
    For Each riga In classifica
        i = i + 1
        indici(i, 1) = CDbl(riga(3))
        indici(i, 2) = riga(2)
        indici(i, 3) = riga(1)
        indici(i, 4) = i
    Next riga
    Set area = foglio.Range(foglio.Cells(1, 1), foglio.Cells(classifica.Count, 4))
    area.Columns(2).NumberFormat = "@"
    area.Columns(3).NumberFormat = "@"
    area.Value2 = indici
    ' Ordine per totale decrescente, poi per atleta e società a parità di totale.
    area.Sort area.Cells(1, 1), 2, area.Cells(1, 2), , 1, area.Cells(1, 3), 1, 2
    Ordine = area.Columns(4).Value2
    quanti = classifica.Count
    If quanti > limite Then quanti = limite
    For i = 1 To quanti
        riga = classifica(CLng(Ordine(i, 1)))
        selezionati.Add riga
    Next i
End Function

Private Sub AccodaColonneGara(ByVal classifica As Collection, ByVal gare As Object)
    Dim riga As Variant
    For Each riga In classifica
        If Not gare.Exists(riga(4)) Then gare.Add riga(4), 0
        If Not gare.Exists(riga(6)) Then gare.Add riga(6), 0
    Next riga
End Sub

Private Sub ScriviFoglio(ByVal foglio As Object, ByVal Denominazione As String, _
        ByVal femmine As Collection, ByVal maschi As Collection)
    Dim colonne As Long, rigaMaschi As Long, ultimaRiga As Long
    Dim Gara As Variant, colonna As Long
    Dim intestazioni() As Variant
    Dim titoloDocumento As Object, area As Object, gare As Object

    Set gare = CreateObject("Scripting.Dictionary")
    gare.CompareMode = vbTextCompare
    AccodaColonneGara femmine, gare
    AccodaColonneGara maschi, gare
    colonne = 5 + gare.Count
    rigaMaschi = 4 + femmine.Count
    ultimaRiga = rigaMaschi + maschi.Count
    If ultimaRiga > 65536 Or colonne > 256 Then
        Err.Raise vbObjectError + 2543, , "La classifica supera i limiti del formato .xls."
    End If

    Set area = foglio.Range(foglio.Cells(1, 1), foglio.Cells(ultimaRiga, colonne))
    area.Font.Name = "Arial"
    area.Font.Size = 10
    area.VerticalAlignment = -4107
    area.RowHeight = 13.5
    foglio.Columns("A").ColumnWidth = 9.85
    foglio.Columns("B").ColumnWidth = 6.28
    foglio.Columns("C").ColumnWidth = 27.28
    foglio.Columns("D").ColumnWidth = 18
    foglio.Columns("E").ColumnWidth = 9.28
    If colonne > 5 Then
        foglio.Range(foglio.Cells(1, 6), foglio.Cells(1, colonne)).ColumnWidth = 6.57
    End If

    Set titoloDocumento = foglio.Range(foglio.Cells(1, 1), foglio.Cells(1, colonne))
    With titoloDocumento
        .Merge
        .HorizontalAlignment = AllineamentoCentro
        .VerticalAlignment = AllineamentoCentro
        .Font.Bold = True
        .WrapText = True
        .NumberFormat = "@"
        .RowHeight = 39
        If Len(Denominazione) > 85 Or colonne < 8 Then .RowHeight = 52
        .Cells(1, 1).Value2 = Denominazione & vbLf & TitoloFoglio
    End With
    ApplicaBordi titoloDocumento, 10

    ReDim intestazioni(1 To 1, 1 To colonne)
    intestazioni(1, 1) = "Posizione"
    intestazioni(1, 2) = "Sesso"
    intestazioni(1, 3) = "Società"
    intestazioni(1, 4) = "Atleta"
    intestazioni(1, 5) = "Totale"
    colonna = 5
    For Each Gara In gare.Keys
        colonna = colonna + 1
        gare(Gara) = colonna
        intestazioni(1, colonna) = Gara
    Next Gara

    ScriviSezione foglio, 2, femmine, gare, intestazioni
    foglio.Rows(rigaMaschi - 1).RowHeight = 12.75
    ScriviSezione foglio, rigaMaschi, maschi, gare, intestazioni
    ImpostaStampa foglio, area
End Sub

Private Sub ScriviSezione(ByVal foglio As Object, ByVal rigaIntestazione As Long, _
        ByVal classifica As Collection, ByVal gare As Object, ByRef intestazioni() As Variant)
    Dim Intestazione As Object, Corpo As Object
    Dim dati() As Variant, riga As Variant
    Dim primaRiga As Long, ultimaRiga As Long, colonne As Long
    Dim i As Long, colonnaUno As Long, colonnaDue As Long, posizione As Long
    Dim Totale As Currency, precedente As Currency

    colonne = UBound(intestazioni, 2)
    Set Intestazione = foglio.Range(foglio.Cells(rigaIntestazione, 1), _
        foglio.Cells(rigaIntestazione, colonne))
    With Intestazione
        .NumberFormat = "@"
        .Value2 = intestazioni
        .Font.Bold = True
        .HorizontalAlignment = AllineamentoCentro
        .Cells(1, 3).HorizontalAlignment = AllineamentoSinistra
        .Interior.Color = RGB(192, 192, 192)
    End With
    ApplicaBordi Intestazione, 11

    If classifica.Count = 0 Then Exit Sub
    primaRiga = rigaIntestazione + 1
    ultimaRiga = rigaIntestazione + classifica.Count
    ReDim dati(1 To classifica.Count, 1 To colonne)
    precedente = -1
    For Each riga In classifica
        i = i + 1
        Totale = riga(3)
        If Totale <> precedente Then posizione = i
        dati(i, 1) = posizione
        precedente = Totale
        dati(i, 2) = riga(0)
        dati(i, 3) = riga(1)
        dati(i, 4) = riga(2)
        dati(i, 5) = CDbl(riga(3))
        colonnaUno = gare(riga(4))
        colonnaDue = gare(riga(6))
        dati(i, colonnaUno) = CDbl(riga(5))
        dati(i, colonnaDue) = dati(i, colonnaDue) + CDbl(riga(7))
    Next riga

    Set Corpo = foglio.Range(foglio.Cells(primaRiga, 1), foglio.Cells(ultimaRiga, colonne))
    With Corpo
        .Columns(1).NumberFormat = "0"
        .Columns(2).HorizontalAlignment = AllineamentoCentro
        .Columns(3).HorizontalAlignment = AllineamentoSinistra
        .Columns(4).HorizontalAlignment = AllineamentoSinistra
        .Columns(3).WrapText = True
        .Columns(4).WrapText = True
    End With
    foglio.Range(foglio.Cells(primaRiga, 2), foglio.Cells(ultimaRiga, 4)).NumberFormat = "@"
    foglio.Range(foglio.Cells(primaRiga, 4), foglio.Cells(ultimaRiga, 5)).Font.Bold = True
    foglio.Range(foglio.Cells(primaRiga, 5), foglio.Cells(ultimaRiga, colonne)).NumberFormat = "0.00"
    Corpo.Columns(5).NumberFormat = "#,##0.00"
    Corpo.Value2 = dati
    If classifica.Count = 1 Then
        ApplicaBordi Corpo, 11
    Else
        ApplicaBordi Corpo, 12
    End If
    Corpo.Rows.AutoFit
End Sub

Private Sub ApplicaBordi(ByVal area As Object, ByVal ultimoBordo As Long)
    Dim indice As Long
    For indice = 7 To ultimoBordo
        With area.Borders(indice)
            .LineStyle = 1
            .Weight = 2
            .Color = RGB(0, 0, 0)
        End With
    Next indice
End Sub

Private Sub ImpostaStampa(ByVal foglio As Object, ByVal area As Object)
    ' Excel può rifiutare PageSetup su una postazione senza stampante configurata.
    On Error GoTo StampanteNonDisponibile
    With foglio.PageSetup
        .PaperSize = 9
        .Orientation = 2
        .LeftMargin = 28.35
        .RightMargin = 28.35
        .TopMargin = 70.87
        .BottomMargin = 70.87
        .HeaderMargin = 36.85
        .FooterMargin = 36.85
        .CenterHorizontally = True
        .PrintArea = area.Address
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = False
    End With
    Exit Sub
StampanteNonDisponibile:
    If Err.Number <> 1004 And Err.Number <> -2146827284 Then
        Err.Raise Err.Number, Err.Source, Err.Description
    End If
End Sub

Private Function DenominazioneManifestazione(ByVal Descrizione As String, ByVal localita As String) As String
    Dim riga As Variant, testo As String
    For Each riga In Split(Replace(Descrizione, vbCr, vbLf), vbLf)
        testo = Trim$(CStr(riga))
        If Len(testo) > 0 Then
            DenominazioneManifestazione = testo
            Exit Function
        End If
    Next riga
    DenominazioneManifestazione = localita
End Function

Private Function NomeFileManifestazione(ByVal testo As String, ByVal idLocalita As Long) As String
    Dim carattere As Variant
    testo = UCase$(testo)
    For Each carattere In Array(".", "'", " ", """")
        testo = Replace(testo, carattere, "")
    Next carattere
    For Each carattere In Array("/", "\", ":", "*", "?", "<", ">", "|")
        testo = Replace(testo, carattere, "-")
    Next carattere
    If Len(testo) = 0 Then testo = "MEETING_" & idLocalita
    NomeFileManifestazione = testo
End Function
