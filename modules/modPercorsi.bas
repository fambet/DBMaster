Attribute VB_Name = "modPercorsi"
Option Compare Database
Option Explicit
' =============================================================================
' modPercorsi
'
' SCOPO
'   Punto unico per tutti i percorsi della postazione:
'   - impostazioni locali della postazione nel file Master.ini accanto a
'     Master.mdb (percorso dell'archivio di rete e modalita' prechiamata);
'   - scelta dell'archivio dati da collegare all'avvio, con verifica che il
'     file sia davvero un archivio valido;
'   - percorso dei loghi (Immagini\<comitato>\<nome standard>).
'
' PERCHE' UN FILE .INI
'   La tabella Parametri sta dentro il frontend: quando si distribuisce un
'   nuovo Master.mdb/MDE viene sostituita e la postazione perde il proprio
'   percorso di rete. Master.ini invece resta nella cartella e non viene
'   toccato dagli aggiornamenti. La tabella Parametri continua comunque a
'   essere aggiornata (per compatibilita' con le maschere che la leggono).
'
' FORMATO DI Master.ini (si puo' modificare anche con il Blocco note)
'   [FIN]
'   PercorsoRete=\\server\condivisa\MeetingDatiFin.mdb   (vuoto = archivio locale)
'   Prechiamata=0                                        (1 = postazione prechiamata)
'   [UISP]
'   PercorsoRete=
'   Prechiamata=0
'
' ORDINE DI RICERCA DELL'ARCHIVIO (TrovaArchivio)
'   1. percorso di rete di Master.ini, se esiste ed e' un archivio valido;
'      se non e' raggiungibile si CHIEDE all'utente se usare quello locale
'      (prima si ripiegava in silenzio: rischio di inserire dati nell'archivio
'      sbagliato mentre le altre postazioni lavorano in rete);
'   2. MeetingDati<Comitato>.mdb accanto a Master.mdb;
'   3. finestra per indicare il file a mano.
'
' Solo late binding e API di Windows: nessun riferimento a librerie.
'
' REGISTRO MODIFICHE
'   16/12/2026  Prima versione (fase 2 della revisione).
' =============================================================================

Private Const NOME_FILE_INI As String = "Master.ini"

#If VBA7 Then
    Private Declare PtrSafe Function IniLeggi Lib "kernel32" Alias "GetPrivateProfileStringA" ( _
        ByVal lpAppName As String, ByVal lpKeyName As String, ByVal lpDefault As String, _
        ByVal lpReturnedString As String, ByVal nSize As Long, ByVal lpFileName As String) As Long
    Private Declare PtrSafe Function IniScrivi Lib "kernel32" Alias "WritePrivateProfileStringA" ( _
        ByVal lpAppName As String, ByVal lpKeyName As String, ByVal lpString As String, _
        ByVal lpFileName As String) As Long
    Private Declare PtrSafe Function UncDaUnita Lib "mpr.dll" Alias "WNetGetConnectionA" ( _
        ByVal lpszLocalName As String, ByVal lpszRemoteName As String, cbRemoteName As Long) As Long
#Else
    Private Declare Function IniLeggi Lib "kernel32" Alias "GetPrivateProfileStringA" ( _
        ByVal lpAppName As String, ByVal lpKeyName As String, ByVal lpDefault As String, _
        ByVal lpReturnedString As String, ByVal nSize As Long, ByVal lpFileName As String) As Long
    Private Declare Function IniScrivi Lib "kernel32" Alias "WritePrivateProfileStringA" ( _
        ByVal lpAppName As String, ByVal lpKeyName As String, ByVal lpString As String, _
        ByVal lpFileName As String) As Long
    Private Declare Function UncDaUnita Lib "mpr.dll" Alias "WNetGetConnectionA" ( _
        ByVal lpszLocalName As String, ByVal lpszRemoteName As String, cbRemoteName As Long) As Long
#End If

' -----------------------------------------------------------------------------
' Cartella del programma, sempre con la barra finale. Es.: C:\Master\
' -----------------------------------------------------------------------------
Public Function CartellaProgramma() As String
    CartellaProgramma = CurrentProject.path
    If Right$(CartellaProgramma, 1) <> "\" Then CartellaProgramma = CartellaProgramma & "\"
End Function

Public Function FileIni() As String
    FileIni = CartellaProgramma() & NOME_FILE_INI
End Function

' Legge un valore da Master.ini. Restituisce predefinito se manca.
Public Function LeggiIni(ByVal sezione As String, ByVal chiave As String, Optional ByVal predefinito As String = "") As String
    Dim buffer As String, n As Long
    buffer = String$(1024, vbNullChar)
    n = IniLeggi(sezione, chiave, predefinito, buffer, Len(buffer), FileIni())
    LeggiIni = Left$(buffer, n)
End Function

' Scrive un valore in Master.ini (crea il file se non esiste).
Public Sub ScriviIni(ByVal sezione As String, ByVal chiave As String, ByVal valore As String)
    IniScrivi sezione, chiave, valore, FileIni()
End Sub

' True se in Master.ini esiste gia' la sezione del comitato.
Private Function SezioneIniPresente(ByVal Comitato As String) As Boolean
    SezioneIniPresente = (LeggiIni(Comitato, "Prechiamata", "#ASSENTE#") <> "#ASSENTE#")
End Function

' -----------------------------------------------------------------------------
' Impostazioni di collegamento della postazione per il comitato (FIN/UISP).
' Al primo avvio con questa versione, se Master.ini non ha ancora la sezione,
' la crea copiando i valori attuali della tabella Parametri.
' -----------------------------------------------------------------------------
Public Sub LeggiImpostazioniCollegamento(ByVal Comitato As String, ByRef percorsoRete As String, ByRef prechiamata As Integer)
    Comitato = UCase$(Trim$(Comitato))
    If Not SezioneIniPresente(Comitato) Then MigraDaParametri Comitato
    percorsoRete = Trim$(LeggiIni(Comitato, "PercorsoRete", ""))
    Select Case LCase$(Trim$(LeggiIni(Comitato, "Prechiamata", "0")))
        Case "auto": prechiamata = -1                  ' da ricavare dai collegamenti attuali
        Case "1": prechiamata = 1
        Case Else: prechiamata = 0
    End Select
End Sub

Public Sub SalvaImpostazioniCollegamento(ByVal Comitato As String, ByVal percorsoRete As String, ByVal prechiamata As Integer)
    Comitato = UCase$(Trim$(Comitato))
    If Len(percorsoRete) > 0 Then percorsoRete = PercorsoUNC(percorsoRete)
    ScriviIni Comitato, "PercorsoRete", percorsoRete
    ScriviIni Comitato, "Prechiamata", IIf(prechiamata <> 0, "1", "0")
End Sub

' Copia in Master.ini i valori presenti oggi in Parametri (solo la prima volta).
Private Sub MigraDaParametri(ByVal Comitato As String)
    Dim rete As String, modo As Long
    On Error Resume Next
    rete = Nz(DLookup("PercorsoRete", "Parametri", "[Comitato]='" & Comitato & "'"), "")
    modo = Nz(DLookup("CollegamentoPrechiamata", "Parametri", "[Comitato]='" & Comitato & "'"), 0)
    On Error GoTo 0
    ' CollegamentoPrechiamata in Parametri: 2 = prechiamata, 1 = normale,
    ' 0 = non ancora salvato (si ricava dai collegamenti: valore "auto")
    ScriviIni Comitato, "PercorsoRete", rete
    ScriviIni Comitato, "Prechiamata", IIf(modo = 2, "1", IIf(modo = 0, "auto", "0"))
    RegistraEvento "modPercorsi", "Creata sezione [" & Comitato & "] di " & NOME_FILE_INI & " da Parametri (rete='" & rete & "')"
End Sub

' -----------------------------------------------------------------------------
' Converte una lettera di unita' di rete nel percorso UNC.
' Es.: Z:\Gare\MeetingDatiFin.mdb -> \\server\gare\MeetingDatiFin.mdb
' Se non e' un'unita' di rete restituisce il percorso invariato.
' -----------------------------------------------------------------------------
Public Function PercorsoUNC(ByVal Percorso As String) As String
    Dim remoto As String, lunghezza As Long
    PercorsoUNC = Percorso
    If Len(Percorso) < 2 Or Mid$(Percorso, 2, 1) <> ":" Then Exit Function
    remoto = String$(512, vbNullChar)
    lunghezza = Len(remoto)
    If UncDaUnita(Left$(Percorso, 2), remoto, lunghezza) = 0 Then
        remoto = Left$(remoto, InStr(remoto, vbNullChar) - 1)
        PercorsoUNC = remoto & Mid$(Percorso, 3)
    End If
End Function

' -----------------------------------------------------------------------------
' ArchivioValido: il file esiste, si apre e contiene le tabelle principali.
' motivo restituisce la spiegazione in caso di esito negativo.
' -----------------------------------------------------------------------------
Public Function ArchivioValido(ByVal Percorso As String, Optional ByRef motivo As String) As Boolean
    Dim db As Object, Nome As Variant
    motivo = ""
    If Len(Percorso) = 0 Then motivo = "percorso vuoto": Exit Function
    On Error GoTo nonRaggiungibile
    If Len(Dir$(Percorso)) = 0 Then motivo = "file non trovato": Exit Function
    On Error GoTo nonApribile
    ' apertura condivisa in sola lettura: non disturba chi lo sta usando
    Set db = DBEngine.OpenDatabase(Percorso, False, True)
    On Error GoTo tabellaMancante
    For Each Nome In Array("MeetingAtleti", "Stagione", "Località")
        If Len(db.TableDefs(CStr(Nome)).Name) = 0 Then Err.Raise 3265
    Next
    ArchivioValido = True
chiudi:
    On Error Resume Next
    If Not db Is Nothing Then db.Close
    Exit Function
nonRaggiungibile:
    motivo = "percorso non raggiungibile (" & Err.Description & ")"
    Resume chiudi
nonApribile:
    motivo = "il file non si apre (" & Err.Description & ")"
    Resume chiudi
tabellaMancante:
    motivo = "il file non contiene le tabelle dell'archivio gare (manca " & Nome & ")"
    Resume chiudi
End Function

' -----------------------------------------------------------------------------
' TrovaArchivio: sceglie l'archivio da collegare all'avvio.
'   comitato     FIN o UISP
'   percorsoRete [in/out] percorso di rete configurato; torna "" se si usa
'                l'archivio locale
'   Restituisce False se l'utente rinuncia: in quel caso l'avvio si ferma.
' -----------------------------------------------------------------------------
Public Function TrovaArchivio(ByVal Comitato As String, ByRef percorsoRete As String) As Boolean
    Dim motivo As String, locale As String, scelto As String, risposta As VbMsgBoxResult
    locale = CartellaProgramma() & "MeetingDati" & StrConv(Comitato, vbProperCase) & ".mdb"

    ' 1. archivio di rete configurato
    If Len(percorsoRete) > 0 Then
        If ArchivioValido(percorsoRete, motivo) Then
            TrovaArchivio = True
            Exit Function
        End If
        RegistraEvento "TrovaArchivio", "Archivio di rete non utilizzabile: " & percorsoRete & " - " & motivo
        risposta = MsgBox("L'archivio di rete configurato non e' utilizzabile:" & vbCrLf & _
                          percorsoRete & vbCrLf & "(" & motivo & ")" & vbCrLf & vbCrLf & _
                          "Si = lavora sull'archivio LOCALE di questa postazione" & vbCrLf & _
                          "No = indica un altro file" & vbCrLf & _
                          "Annulla = chiudi e riprova piu' tardi", _
                          vbExclamation + vbYesNoCancel + vbDefaultButton3, "Archivio di rete non raggiungibile")
        Select Case risposta
            Case vbYes: percorsoRete = ""
            Case vbNo: GoTo scegliFile
            Case Else: Exit Function
        End Select
    End If

    ' 2. archivio standard accanto a Master.mdb
    If ArchivioValido(locale, motivo) Then
        TrovaArchivio = True
        Exit Function
    End If
    RegistraEvento "TrovaArchivio", "Archivio locale non utilizzabile: " & locale & " - " & motivo
    MsgBox "Archivio dati non trovato accanto al programma:" & vbCrLf & locale & vbCrLf & _
           "(" & motivo & ")" & vbCrLf & vbCrLf & "Indica il file dell'archivio dati.", vbExclamation, "Archivio dati"

scegliFile:
    ' 3. scelta manuale
    scelto = ScegliFileArchivio(Comitato)
    If Len(scelto) = 0 Then Exit Function
    If Not ArchivioValido(scelto, motivo) Then
        MsgBox "Il file scelto non e' un archivio valido:" & vbCrLf & scelto & vbCrLf & "(" & motivo & ")", vbCritical, "Archivio dati"
        Exit Function
    End If
    ' un file scelto a mano diverso da quello standard diventa il "percorso di rete"
    If StrComp(scelto, locale, vbTextCompare) = 0 Then percorsoRete = "" Else percorsoRete = PercorsoUNC(scelto)
    TrovaArchivio = True
End Function

' Finestra di scelta del file (oggetto FileDialog di Access, late binding).
Private Function ScegliFileArchivio(ByVal Comitato As String) As String
    Dim fd As Object
    On Error GoTo Fine
    Set fd = Application.FileDialog(3)          ' 3 = msoFileDialogFilePicker
    fd.Title = "Archivio dati " & Comitato
    fd.AllowMultiSelect = False
    fd.InitialFileName = CartellaProgramma()
    fd.Filters.Clear
    fd.Filters.Add "Archivi Access", "*.mdb;*.accdb"
    If fd.Show Then ScegliFileArchivio = fd.SelectedItems(1)
Fine:
End Function

' -----------------------------------------------------------------------------
' PercorsoLogo: percorso completo di un'immagine con nome standard.
'   Cerca prima in <programma>\Immagini\<comitato>\, poi nella cartella del
'   programma (dove CopiaImmagini copia i file). "" se non la trova.
'   nomeFile puo' contenere anche un percorso: conta solo il nome finale.
' -----------------------------------------------------------------------------
Public Function PercorsoLogo(ByVal NomeFile As String, Optional ByVal Comitato As String = "") As String
    Dim candidato As String
    If InStrRev(NomeFile, "\") > 0 Then NomeFile = Mid$(NomeFile, InStrRev(NomeFile, "\") + 1)
    If Len(NomeFile) = 0 Then Exit Function
    If Len(Comitato) = 0 Then Comitato = ComitatoCorrente()
    candidato = CartellaProgramma() & "Immagini\" & Comitato & "\" & NomeFile
    If Len(Dir$(candidato)) > 0 Then PercorsoLogo = candidato: Exit Function
    candidato = CartellaProgramma() & NomeFile
    If Len(Dir$(candidato)) > 0 Then PercorsoLogo = candidato
End Function

' -----------------------------------------------------------------------------
' ImpostaLoghiReport: da chiamare in Report_Open. Per ogni controllo immagine
' del report ricalcola il percorso dell'immagine con PercorsoLogo, cosi' il
' report funziona in qualsiasi cartella (niente percorsi fissi C:\Master\...)
' e non dipende dalla cartella corrente.
' -----------------------------------------------------------------------------
Public Sub ImpostaLoghiReport(ByVal rpt As Object)
    Const acImage As Long = 103
    Dim ctl As Object, nuovo As String
    On Error Resume Next
    For Each ctl In rpt.Controls
        If ctl.ControlType = acImage Then
            If Len(ctl.Picture) > 0 And ctl.Picture <> "(nessuna)" And ctl.Picture <> "(none)" Then
                nuovo = PercorsoLogo(ctl.Picture)
                If Len(nuovo) > 0 Then ctl.Picture = nuovo
            End If
        End If
    Next
End Sub

' Comitato attivo (FIN/UISP) letto dalla maschera Inizio; FIN se non aperta.
Public Function ComitatoCorrente() As String
    On Error Resume Next
    ComitatoCorrente = UCase$(Trim$(Nz(Forms!inizio!Comitato, "FIN")))
    If Len(ComitatoCorrente) = 0 Then ComitatoCorrente = "FIN"
End Function
