Attribute VB_Name = "modEsportazioneRisultatiUISP"
Option Compare Database
Option Explicit

' Accoda i passaggi individuali UISP alle righe risultato gia' predisposte.
Public Sub AccodaPassaggiUISP()
    Dim db As Object
    Dim rsRisultati As Object
    Dim rsPassaggi As Object
    Dim rsDestinazione As Object
    Dim campiDaCopiare As Variant
    Dim Registrazione As Variant
    Dim sql As String
    Dim campoIdGara As String
    Dim i As Long
    Dim numeroErrore As Long
    Dim descrizioneErrore As String

    On Error GoTo GestioneErrore

    Set db = CurrentDb
    campoIdGara = "IdGaraLocalit" & ChrW(&HE0)
    Set rsRisultati = db.OpenRecordset( _
        "SELECT * FROM EsportazioneCsv " & _
        "WHERE Staffetta=False AND Tipo_risultato='R'", 4)
    Set rsDestinazione = db.OpenRecordset("EsportazioneCsv", 2)
    If rsRisultati.Fields.Count < 32 Or rsDestinazione.Fields.Count < 32 Then
        Err.Raise vbObjectError + 740, "AccodaPassaggiUISP", _
                  "La tabella EsportazioneCsv non ha la struttura attesa."
    End If

    ' Indici fisici dei campi da replicare dalla riga R.
    ' Tempo, stato, tipo, passaggio, punteggio e cartellino vengono valorizzati sotto.
    campiDaCopiare = Array(0, 1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, _
                            13, 14, 16, 18, 21, 22, 23, 24, 25, 26, 27, 29)

    Do While Not rsRisultati.EOF
        Registrazione = rsRisultati.Fields("Registrazione").Value
        If Not IsNull(Registrazione) Then
            sql = "SELECT P.* FROM Passaggi AS P " & _
                  "INNER JOIN MeetingIscrizioni AS MI " & _
                  "ON (P.[" & campoIdGara & "]=MI.[" & campoIdGara & "]) " & _
                  "AND (P.CodiceAtleta=MI.CodiceAtleta) " & _
                  "WHERE MI.Registrazione=" & CStr(Registrazione) & _
                  " ORDER BY P.NumPassaggio"
            Set rsPassaggi = db.OpenRecordset(sql, 4)

            Do While Not rsPassaggi.EOF
                rsDestinazione.AddNew
                For i = LBound(campiDaCopiare) To UBound(campiDaCopiare)
                    rsDestinazione.Fields(campiDaCopiare(i)).Value = _
                        rsRisultati.Fields(campiDaCopiare(i)).Value
                Next i

                rsDestinazione.Fields("Progressivo_staffettista").Value = Null
                rsDestinazione.Fields("Tempo_risultato").Value = _
                    Format$(Nz(rsPassaggi.Fields("Min").Value, 0), "00") & _
                    Format$(Nz(rsPassaggi.Fields("Sec").Value, 0), "00") & _
                    Format$(Nz(rsPassaggi.Fields("Cent").Value, 0), "00")
                If Nz(rsPassaggi.Fields("Squalifica").Value, False) Then
                    rsDestinazione.Fields("Status").Value = "S"
                Else
                    rsDestinazione.Fields("Status").Value = "_"
                End If
                rsDestinazione.Fields("Tipo_risultato").Value = "P"
                rsDestinazione.Fields("Passaggio").Value = _
                    rsPassaggi.Fields("Distanza").Value
                rsDestinazione.Fields("Punteggio_ottenuto").Value = Null
                rsDestinazione.Fields("Numero_Cartellino").Value = _
                    rsRisultati.Fields("Numero_Cartellino").Value
                rsDestinazione.Fields("Staffetta").Value = False
                rsDestinazione.Update

                rsPassaggi.MoveNext
            Loop
            rsPassaggi.Close
            Set rsPassaggi = Nothing
        End If
        rsRisultati.MoveNext
    Loop

uscita:
    On Error Resume Next
    If Not rsPassaggi Is Nothing Then rsPassaggi.Close
    If Not rsRisultati Is Nothing Then rsRisultati.Close
    If Not rsDestinazione Is Nothing Then rsDestinazione.Close
    Set rsPassaggi = Nothing
    Set rsRisultati = Nothing
    Set rsDestinazione = Nothing
    Set db = Nothing
    On Error GoTo 0
    If numeroErrore <> 0 Then Err.Raise numeroErrore, "AccodaPassaggiUISP", descrizioneErrore
    Exit Sub

GestioneErrore:
    numeroErrore = Err.Number
    descrizioneErrore = Err.Description
    Resume uscita
End Sub

' Esporta il querydef comune FIN/UISP con i 30 campi e la codifica prevista.
' Il campo interno storico viene esposto con l'intestazione ufficiale corretta.
Public Sub EsportaCsvRisultati(ByVal percorsoFile As String)
    Dim rs As Object
    Dim stream As Object
    Dim intestazioni As Variant
    Dim riga As String
    Dim valore As String
    Dim i As Long
    Dim numeroErrore As Long
    Dim descrizioneErrore As String
    Dim letteraA As String

    On Error GoTo GestioneErrore

    letteraA = ChrW(&HE0)
    intestazioni = Array( _
        "Codice_gara", "Categoria_gara_programma", "Sesso_gara", _
        "Dall_Anno_nascita", "All_Anno_nascita", "Livello_gara", _
        "Codice_atleta", "Cognome", "Nome", "Codice_societ" & letteraA, _
        "Denominazione_societ" & letteraA, _
        "Progressivo_societ" & letteraA & "_staffetta", _
        "Progressivo_staffettista", "Batteria", "Corsia", _
        "Tempo_risultato", "Cronometraggio", "Status", _
        "Motivazione_squalifica", "Tipo_risultato", "Passaggio", _
        "Nome_manifestazione", "Data_Gara", "Ora_gara", "Vasca", _
        "Luogo_gara", "Piazzamento", "Fuori_classifica", _
        "Punteggio_ottenuto", "Numero_cartellino")

    Set rs = CurrentDb.OpenRecordset("EsportazionePerFederNuoto", 4)
    If rs.Fields.Count <> 30 Then
        Err.Raise vbObjectError + 741, "EsportaCsvRisultati", _
                  "Il recordset di esportazione non contiene i 30 campi previsti."
    End If

    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 2
    stream.Charset = "utf-8"
    stream.Open
    stream.WriteText Join(intestazioni, ";") & vbCrLf, 0

    Do While Not rs.EOF
        riga = vbNullString
        For i = 0 To 29
            If i > 0 Then riga = riga & ";"
            If IsNull(rs.Fields(i).Value) Then
                valore = vbNullString
            Else
                valore = CStr(rs.Fields(i).Value)
            End If
            riga = riga & CampoCsv(valore)
        Next i
        stream.WriteText riga & vbCrLf, 0
        rs.MoveNext
    Loop

    stream.SaveToFile percorsoFile, 2

uscita:
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close
    If Not stream Is Nothing Then stream.Close
    Set rs = Nothing
    Set stream = Nothing
    On Error GoTo 0
    If numeroErrore <> 0 Then Err.Raise numeroErrore, "EsportaCsvRisultati", descrizioneErrore
    Exit Sub

GestioneErrore:
    numeroErrore = Err.Number
    descrizioneErrore = Err.Description
    Resume uscita
End Sub

Private Function CampoCsv(ByVal testo As String) As String
    If InStr(1, testo, ";", vbBinaryCompare) > 0 _
       Or InStr(1, testo, Chr$(34), vbBinaryCompare) > 0 _
       Or InStr(1, testo, vbCr, vbBinaryCompare) > 0 _
       Or InStr(1, testo, vbLf, vbBinaryCompare) > 0 Then
        CampoCsv = Chr$(34) & Replace(testo, Chr$(34), Chr$(34) & Chr$(34)) & Chr$(34)
    Else
        CampoCsv = testo
    End If
End Function


' Adegua i campi temporanei ai codici UISP: CF (16) e IdGara (fino a 7).
Public Sub EnsureEsportazioneCsvCampiUisp()
    Dim db As Object
    Set db = CurrentDb
    If db.TableDefs("EsportazioneCsv").Fields("Codice_atleta").Size < 16 Then
        db.Execute "ALTER TABLE [EsportazioneCsv] ALTER COLUMN [Codice_atleta] TEXT(16)", DbFailOnError
    End If
    If db.TableDefs("EsportazioneCsv").Fields("Codice_società").Size < 16 Then
        db.Execute "ALTER TABLE [EsportazioneCsv] ALTER COLUMN [Codice_società] TEXT(16)", DbFailOnError
    End If
    If db.TableDefs("EsportazioneCsv").Fields("Codice_gara").Size < 7 Then
        db.Execute "ALTER TABLE [EsportazioneCsv] ALTER COLUMN [Codice_gara] TEXT(7)", DbFailOnError
    End If
    Set db = Nothing
End Sub

' Mappa IdGara UISP partendo dalla registrazione dei risultati individuali.
' UISP: riporta il cartellino per risultato e passaggi individuali.
' La registrazione identifica la riga originale in MeetingIscrizioni.
Public Sub AggiornaCartelliniUISP()
    CurrentDb.Execute _
        "UPDATE [EsportazioneCsv] AS E INNER JOIN [MeetingIscrizioni] AS MI " & _
        "ON E.[Registrazione]=MI.[Registrazione] " & _
        "SET E.[Numero_Cartellino]=Nz(CStr(MI.[NumeroCartellino]),'') " & _
        "WHERE E.[Staffetta]=False", DbFailOnError
End Sub

' La relazione per le staffette passa dalla registrazione della staffetta.
Public Sub CodificaGareUISP()
    CurrentDb.Execute _
        "UPDATE [EsportazioneCsv] AS E INNER JOIN ([MeetingIscrizioni] AS MI " & _
        "INNER JOIN [GareLocalità] AS GL ON MI.[IdGaraLocalità]=GL.[IdGaraLocalità]) " & _
        "ON E.[Registrazione]=MI.[Registrazione] " & _
        "SET E.[Codice_gara]=GL.[IdGara] WHERE E.[Staffetta]=False", DbFailOnError
    CurrentDb.Execute _
        "UPDATE [EsportazioneCsv] AS E INNER JOIN ([Staffette] AS S " & _
        "INNER JOIN [GareLocalità] AS GL ON S.[IdGaraLocalità]=GL.[IdGaraLocalità]) " & _
        "ON E.[Registrazione]=S.[Registrazione] " & _
        "SET E.[Codice_gara]=GL.[IdGara] WHERE E.[Staffetta]=True", DbFailOnError
End Sub
