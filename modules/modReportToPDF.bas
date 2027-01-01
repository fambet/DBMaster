Attribute VB_Name = "modReportToPDF"
Option Compare Database
Option Explicit

' =============================================================================
' modReportToPDF - salvataggio dei report in PDF          (rev. 01/01/2027)
'
' File identico in DBMaster e DBMeeting: se si corregge qui, copiare la stessa
' correzione nell'altro programma.
'
' Usa solo l'esportazione PDF compresa in Access. REQUISITO: Access 2010 o
' successivo, a 32 o a 64 bit, anche nella versione Runtime.
'
' Fino al 2026 qui c'era il componente di Stephen Lebans, che passava dal
' formato Snapshot e da due librerie (StrStorage.dll e dynapdf.dll). Serviva
' solo ad Access 2007 e precedenti: le due DLL non servono piu'.
'
' CHI LO USA
'   - pulsante PDF della barra "Stampa"       Nuoto.ReportPdf (i due programmi)
'   - programma gare per societa' (DBMeeting) Nuoto.ProgrammaGareSocietaPdf e
'                                             Nuoto.ProgrammaGareEvidenziatoPdf
'   - classifiche combinate (DBMaster)        modClassificheCombinate.ClCombPdf
' =============================================================================

' Nome del formato PDF per DoCmd.OutputTo. Non tradurlo e non cambiarlo.
Private Const FORMATO_PDF As String = "PDFFormat(*.pdf)"

' -----------------------------------------------------------------------------
' ConvertReportToPDF: salva un report in PDF e, se richiesto, lo apre.
'
'   RptName         nome del report. Se e' gia' aperto in anteprima viene
'                   salvato cosi' come si vede, filtri compresi.
'   OutputPDFname   percorso completo del PDF; se esiste viene sovrascritto.
'                   Se manca, il file va nella cartella temporanea di Windows
'                   con nome del report, data e ora.
'   StartPDFViewer  True (normale) = apre il PDF appena creato.
'
'   SnapshotName e ShowSaveFileDialog NON sono usati: restano solo per tenere
'   al loro posto gli altri parametri nelle chiamate gia' scritte, per esempio
'   ConvertReportToPDF(DocName, , NomeFile, , False).
'
'   Restituisce True se il PDF e' stato creato.
'
'   ERRORI: se il chiamante ha indicato il file, l'errore torna a lui, che lo
'   segnala e interrompe il suo giro (es. una societa' dopo l'altra). Senza
'   nome file (pulsante PDF) il messaggio viene mostrato da qui.
'   Causa piu' frequente: il PDF da sovrascrivere e' aperto in un lettore.
' -----------------------------------------------------------------------------
Public Function ConvertReportToPDF( _
    Optional RptName As String = "", _
    Optional SnapshotName As String = "", _
    Optional OutputPDFname As String = "", _
    Optional ShowSaveFileDialog As Boolean = False, _
    Optional StartPDFViewer As Boolean = True) As Boolean

    Dim FilePdf As String

    On Error GoTo errore

    FilePdf = OutputPDFname
    If Len(FilePdf) = 0 Then FilePdf = NomePdfTemporaneo(RptName)

    ' Il lavoro vero lo fa tutto Access, con questa sola istruzione.
    DoCmd.OutputTo acOutputReport, RptName, FORMATO_PDF, FilePdf
    ConvertReportToPDF = True

    ' Apertura con il programma associato ai PDF. ShellExecute (modulo API)
    ' restituisce un valore fino a 32 quando l'apertura non riesce: il PDF
    ' pero' esiste, quindi si dice dove trovarlo.
    If StartPDFViewer Then
        If ShellExecute(Application.hWndAccessApp, "open", FilePdf, vbNullString, vbNullString, 1) <= 32 Then
            MsgBox "Il PDF e' stato creato ma non e' stato possibile aprirlo." & vbCrLf & vbCrLf & _
                   FilePdf, vbInformation, "PDF"
        End If
    End If

uscita:
    Exit Function

errore:
    ' File indicato dal chiamante: l'errore passa a lui, com'era prima.
    If Len(OutputPDFname) > 0 Then Err.Raise Err.Number, Err.Source, Err.Description
    GestisciErrore "modReportToPDF.ConvertReportToPDF", "report " & RptName
    Resume uscita
End Function

' -----------------------------------------------------------------------------
' NomePdfTemporaneo: percorso del PDF quando il chiamante non ne indica uno,
' per esempio  ...\Temp\reportrisultati_20270101_153012.pdf
' -----------------------------------------------------------------------------
Private Function NomePdfTemporaneo(ByVal NomeReport As String) As String
    Const VIETATI As String = "\/:*?""<>|"      ' caratteri vietati nei nomi dei file
    Dim i As Integer

    For i = 1 To Len(VIETATI)
        NomeReport = Replace(NomeReport, Mid$(VIETATI, i, 1), "_")
    Next i
    NomePdfTemporaneo = Environ$("TEMP") & "\" & NomeReport & "_" & _
                        Format$(Now, "yyyymmdd_hhnnss") & ".pdf"
End Function
