Attribute VB_Name = "modCredenzialiFtp"
Option Compare Database
Option Explicit
' =============================================================================
' modCredenzialiFtp
'
' SCOPO
'   Conservare e leggere le credenziali FTP e caricare i file con UploadFTP
'   (spostata qui da Nuoto.bas) senza scrivere server, utente o password
'   in chiaro nel codice.
'
' DOVE STANNO
'   Tabella locale ConfigFtp dentro il frontend (Master.mdb, dbmeeting.mdb o MDE).
'   - NON e' nell'elenco TablesToExportData di Version Control, quindi non
'     finisce nell'export di testo ne' su git.
'   - Viaggia dentro l'MDE: ogni postazione resta autonoma, senza file
'     esterni da configurare.
'
' COME SONO PROTETTE
'   La password e' cifrata con AES-256 tramite la CryptoAPI di Windows e
'   salvata in Base64. La chiave deriva dalla frase restituita da
'   FraseOscuramento() nel modulo modSegretoLocale, che non va su git.
'   E' un oscuramento robusto contro chi apre il file o lo legge con un
'   editor; NON protegge da chi ha il codice sorgente di questo modulo.
'
' MANUTENZIONE (finestra Immediata, Ctrl+G)
'   ImpostaCredenzialiFtp "TOSCANA"      -> chiede e salva i dati del profilo
'   ImpostaCredenzialiFtp "UISPONLINE"
'   ElencaProfiliFtp                     -> mostra i profili (senza password)
'
' REGISTRO MODIFICHE
'   16/12/2026  Prima versione: sostituisce le credenziali scritte in UploadFTP.
'               Solo late binding: nessun riferimento a librerie (DAO come Object,
'               MSXML con CreateObject, CryptoAPI via Declare di Windows).
'               Frase di cifratura spostata in modSegretoLocale (fuori da git).
'   17/12/2026  Portato in DBMeeting dalla versione di DBMaster; costanti DAO
'               private qui dentro.
'   18/12/2026  MODULO COMUNE: file identico in DBMaster e DBMeeting. La scelta
'               del profilo, diversa nei due programmi, e' uscita da qui ed e'
'               nella funzione ProfiloFtpApplicativo, che ogni programma ha nel
'               proprio modulo di costanti (DBMaster: modCostantiApplicativo,
'               DBMeeting: modDBMCostanti). Correggere questo file in un
'               programma vuol dire copiarlo uguale anche nell'altro.
'   19/12/2026  Aggiunta UploadFTPElenco (piu' file, sottocartella remota,
'               nessun messaggio): la usa la pubblicazione risultati v2.
'               UploadFTP non e' cambiata.
'   27/12/2026  Aggiunta ScaricaFTPElenco: legge file DAL sito (funzioni FTP di
'               Windows, nessun programma esterno). La usa la pubblicazione v2
'               per ricostruire i file locali quando si cambia PC.
' =============================================================================

' La frase di cifratura NON sta qui: la restituisce FraseOscuramento()
' del modulo modSegretoLocale, escluso da git (.gitignore).

Private Const CF_TABELLA As String = "ConfigFtp"

' Valori DAO (late binding): privati per non dipendere da altri moduli.
Private Const CF_dbOpenDynaset As Long = 2
Private Const CF_dbOpenSnapshot As Long = 4
Private Const CF_dbFailOnError As Long = 128

Private Const PROV_RSA_AES As Long = 24
Private Const CRYPT_VERIFYCONTEXT As Long = &HF0000000
Private Const CALG_SHA_256 As Long = &H800C&
Private Const CALG_AES_256 As Long = &H6610&
Private Const LUNGHEZZA_CHIAVE_256 As Long = &H1000000   ' 256 bit nella parte alta dei flag

#If VBA7 Then
    Private Declare PtrSafe Function CryptAcquireContext Lib "advapi32.dll" Alias "CryptAcquireContextW" ( _
        ByRef phProv As LongPtr, ByVal pszContainer As LongPtr, ByVal pszProvider As LongPtr, _
        ByVal dwProvType As Long, ByVal dwFlags As Long) As Long
    Private Declare PtrSafe Function CryptReleaseContext Lib "advapi32.dll" ( _
        ByVal hProv As LongPtr, ByVal dwFlags As Long) As Long
    Private Declare PtrSafe Function CryptCreateHash Lib "advapi32.dll" ( _
        ByVal hProv As LongPtr, ByVal Algid As Long, ByVal hKey As LongPtr, _
        ByVal dwFlags As Long, ByRef phHash As LongPtr) As Long
    Private Declare PtrSafe Function CryptHashData Lib "advapi32.dll" ( _
        ByVal hHash As LongPtr, ByRef pbData As Byte, ByVal dwDataLen As Long, ByVal dwFlags As Long) As Long
    Private Declare PtrSafe Function CryptDeriveKey Lib "advapi32.dll" ( _
        ByVal hProv As LongPtr, ByVal Algid As Long, ByVal hBaseData As LongPtr, _
        ByVal dwFlags As Long, ByRef phKey As LongPtr) As Long
    Private Declare PtrSafe Function CryptEncrypt Lib "advapi32.dll" ( _
        ByVal hKey As LongPtr, ByVal hHash As LongPtr, ByVal Final As Long, ByVal dwFlags As Long, _
        ByRef pbData As Byte, ByRef pdwDataLen As Long, ByVal dwBufLen As Long) As Long
    Private Declare PtrSafe Function CryptDecrypt Lib "advapi32.dll" ( _
        ByVal hKey As LongPtr, ByVal hHash As LongPtr, ByVal Final As Long, ByVal dwFlags As Long, _
        ByRef pbData As Byte, ByRef pdwDataLen As Long) As Long
    Private Declare PtrSafe Function CryptDestroyKey Lib "advapi32.dll" (ByVal hKey As LongPtr) As Long
    Private Declare PtrSafe Function CryptDestroyHash Lib "advapi32.dll" (ByVal hHash As LongPtr) As Long
#Else
    Private Declare Function CryptAcquireContext Lib "advapi32.dll" Alias "CryptAcquireContextW" ( _
        ByRef phProv As Long, ByVal pszContainer As Long, ByVal pszProvider As Long, _
        ByVal dwProvType As Long, ByVal dwFlags As Long) As Long
    Private Declare Function CryptReleaseContext Lib "advapi32.dll" ( _
        ByVal hProv As Long, ByVal dwFlags As Long) As Long
    Private Declare Function CryptCreateHash Lib "advapi32.dll" ( _
        ByVal hProv As Long, ByVal Algid As Long, ByVal hKey As Long, _
        ByVal dwFlags As Long, ByRef phHash As Long) As Long
    Private Declare Function CryptHashData Lib "advapi32.dll" ( _
        ByVal hHash As Long, ByRef pbData As Byte, ByVal dwDataLen As Long, ByVal dwFlags As Long) As Long
    Private Declare Function CryptDeriveKey Lib "advapi32.dll" ( _
        ByVal hProv As Long, ByVal Algid As Long, ByVal hBaseData As Long, _
        ByVal dwFlags As Long, ByRef phKey As Long) As Long
    Private Declare Function CryptEncrypt Lib "advapi32.dll" ( _
        ByVal hKey As Long, ByVal hHash As Long, ByVal Final As Long, ByVal dwFlags As Long, _
        ByRef pbData As Byte, ByRef pdwDataLen As Long, ByVal dwBufLen As Long) As Long
    Private Declare Function CryptDecrypt Lib "advapi32.dll" ( _
        ByVal hKey As Long, ByVal hHash As Long, ByVal Final As Long, ByVal dwFlags As Long, _
        ByRef pbData As Byte, ByRef pdwDataLen As Long) As Long
    Private Declare Function CryptDestroyKey Lib "advapi32.dll" (ByVal hKey As Long) As Long
    Private Declare Function CryptDestroyHash Lib "advapi32.dll" (ByVal hHash As Long) As Long
#End If

' Funzioni FTP di Windows (wininet.dll), usate solo da ScaricaFTPElenco: nella
' cartella del programma c'e' ncftpput (invio) ma non il programma per ricevere.
#If VBA7 Then
    Private Declare PtrSafe Function NetApri Lib "wininet.dll" Alias "InternetOpenA" ( _
        ByVal sAgente As String, ByVal lTipo As Long, ByVal sProxy As String, ByVal sEsclusi As String, ByVal lFlag As Long) As LongPtr
    Private Declare PtrSafe Function NetCollega Lib "wininet.dll" Alias "InternetConnectA" ( _
        ByVal hNet As LongPtr, ByVal sServer As String, ByVal nPorta As Integer, ByVal sUtente As String, ByVal sPassword As String, _
        ByVal lServizio As Long, ByVal lFlag As Long, ByVal lContesto As LongPtr) As LongPtr
    Private Declare PtrSafe Function NetOpzione Lib "wininet.dll" Alias "InternetSetOptionA" ( _
        ByVal hNet As LongPtr, ByVal lOpzione As Long, ByRef lValore As Long, ByVal lLunghezza As Long) As Long
    Private Declare PtrSafe Function NetScarica Lib "wininet.dll" Alias "FtpGetFileA" ( _
        ByVal hFtp As LongPtr, ByVal sRemoto As String, ByVal sLocale As String, ByVal lNonSovrascrivere As Long, _
        ByVal lAttributi As Long, ByVal lFlag As Long, ByVal lContesto As LongPtr) As Long
    Private Declare PtrSafe Function NetRisposta Lib "wininet.dll" Alias "InternetGetLastResponseInfoA" ( _
        ByRef lErrore As Long, ByVal sTesto As String, ByRef lLunghezza As Long) As Long
    Private Declare PtrSafe Function NetChiudi Lib "wininet.dll" Alias "InternetCloseHandle" (ByVal hNet As LongPtr) As Long
#Else
    Private Declare Function NetApri Lib "wininet.dll" Alias "InternetOpenA" ( _
        ByVal sAgente As String, ByVal lTipo As Long, ByVal sProxy As String, ByVal sEsclusi As String, ByVal lFlag As Long) As Long
    Private Declare Function NetCollega Lib "wininet.dll" Alias "InternetConnectA" ( _
        ByVal hNet As Long, ByVal sServer As String, ByVal nPorta As Integer, ByVal sUtente As String, ByVal sPassword As String, _
        ByVal lServizio As Long, ByVal lFlag As Long, ByVal lContesto As Long) As Long
    Private Declare Function NetOpzione Lib "wininet.dll" Alias "InternetSetOptionA" ( _
        ByVal hNet As Long, ByVal lOpzione As Long, ByRef lValore As Long, ByVal lLunghezza As Long) As Long
    Private Declare Function NetScarica Lib "wininet.dll" Alias "FtpGetFileA" ( _
        ByVal hFtp As Long, ByVal sRemoto As String, ByVal sLocale As String, ByVal lNonSovrascrivere As Long, _
        ByVal lAttributi As Long, ByVal lFlag As Long, ByVal lContesto As Long) As Long
    Private Declare Function NetRisposta Lib "wininet.dll" Alias "InternetGetLastResponseInfoA" ( _
        ByRef lErrore As Long, ByVal sTesto As String, ByRef lLunghezza As Long) As Long
    Private Declare Function NetChiudi Lib "wininet.dll" Alias "InternetCloseHandle" (ByVal hNet As Long) As Long
#End If

' -----------------------------------------------------------------------------
' LeggiCredenzialiFtp
'   Restituisce True e riempie i parametri se il profilo esiste in ConfigFtp.
'   Restituisce False (senza errori) se il profilo manca: chi chiama decide
'   cosa fare, di solito avvisare e non caricare.
'   Chiamata da: UploadFTP (in questo modulo).
' -----------------------------------------------------------------------------
Public Function LeggiCredenzialiFtp(ByVal profilo As String, ByRef server As String, _
                                    ByRef utente As String, ByRef password As String, _
                                    ByRef cartellaRemota As String) As Boolean
    Dim rs As Object

    If Not EsisteTabellaConfig() Then Exit Function
    Set rs = CurrentDb.OpenRecordset("SELECT * FROM [" & CF_TABELLA & "] WHERE [Profilo]='" & _
                                     Replace(profilo, "'", "''") & "'", CF_dbOpenSnapshot)
    If Not rs.EOF Then
        server = Nz(rs!server, "")
        utente = Nz(rs!utente, "")
        cartellaRemota = Nz(rs!cartellaRemota, "/")
        password = Decifra(Nz(rs!PasswordCifrata, ""))
        LeggiCredenzialiFtp = (Len(server) > 0 And Len(utente) > 0)
    End If
    rs.Close
End Function

' -----------------------------------------------------------------------------
' ImpostaCredenzialiFtp
'   Uso di manutenzione: chiede server, utente, password e cartella remota
'   del profilo e li salva (password cifrata). Se il profilo esiste lo
'   sovrascrive. Crea la tabella ConfigFtp alla prima esecuzione.
'   Dopo l'uso: compilare l'MDE e distribuirlo alle postazioni.
' -----------------------------------------------------------------------------
Public Sub ImpostaCredenzialiFtp(ByVal profilo As String)
    Dim server As String, utente As String, password As String, cartella As String
    Dim db As Object

    profilo = UCase$(Trim$(profilo))
    If Len(profilo) = 0 Then Exit Sub
    If FraseOscuramento() = FRASE_SEGNAPOSTO Then
        MsgBox "Imposta prima una frase tua in modSegretoLocale.FraseOscuramento.", vbExclamation, "Credenziali FTP"
        Exit Sub
    End If
    server = Trim$(InputBox("Server FTP del profilo " & profilo & " (es. ftp.sito.it):", "Credenziali FTP"))
    If Len(server) = 0 Then Exit Sub
    utente = Trim$(InputBox("Utente FTP:", "Credenziali FTP"))
    If Len(utente) = 0 Then Exit Sub
    password = InputBox("Password FTP (verra' salvata cifrata):", "Credenziali FTP")
    If Len(password) = 0 Then Exit Sub
    cartella = Trim$(InputBox("Cartella remota di destinazione:", "Credenziali FTP", "/"))
    If Len(cartella) = 0 Then cartella = "/"

    CreaTabellaConfig
    Set db = CurrentDb
    db.Execute "DELETE FROM [" & CF_TABELLA & "] WHERE [Profilo]='" & Replace(profilo, "'", "''") & "'", CF_dbFailOnError
    With db.OpenRecordset(CF_TABELLA, CF_dbOpenDynaset)
        .AddNew
        !profilo = profilo
        !server = server
        !utente = utente
        !PasswordCifrata = cifra(password)
        !cartellaRemota = cartella
        .Update
        .Close
    End With
    MsgBox "Profilo " & profilo & " salvato.", vbInformation, "Credenziali FTP"
End Sub

' -----------------------------------------------------------------------------
' ElencaProfiliFtp: stampa nella finestra Immediata i profili, senza password.
' -----------------------------------------------------------------------------
Public Sub ElencaProfiliFtp()
    Dim rs As Object
    If Not EsisteTabellaConfig() Then
        Debug.Print "Tabella " & CF_TABELLA & " assente: usare ImpostaCredenzialiFtp."
        Exit Sub
    End If
    Set rs = CurrentDb.OpenRecordset("SELECT Profilo, Server, Utente, CartellaRemota FROM [" & CF_TABELLA & "]", CF_dbOpenSnapshot)
    Do Until rs.EOF
        Debug.Print rs!profilo, rs!server, rs!utente, rs!cartellaRemota
        rs.MoveNext
    Loop
    rs.Close
End Sub

' -----------------------------------------------------------------------------
' UploadFTP
'   Carica un file (pagine html dei risultati, indici, classifiche) sul server
'   FTP del settore. Chiamata dalle funzioni di pubblicazione web in Nuoto.bas
'   (CreaIndiceGare, risultatiWeb, ...).
'
'   Le credenziali NON sono scritte qui: vengono lette dalla tabella locale
'   ConfigFtp tramite modCredenzialiFtp.LeggiCredenzialiFtp.
'   La password non compare nemmeno sulla riga di comando: ncftpput la legge
'   da un file temporaneo (-f) che viene cancellato subito dopo il caricamento.
'
'   Parametri
'     Percorso        cartella locale del file, con "\" finale
'     NomeFile        nome del file da caricare
'     flagMsgSuccess  0 = messaggio "Caricamento completato", 1 = silenzioso
' -----------------------------------------------------------------------------
Public Sub UploadFTP(Percorso As String, NomeFile As String, Optional flagMsgSuccess As Integer = 0)
    Dim profilo As String, motivo As String
    Dim server As String, utente As String, password As String, cartellaRemota As String
    Dim fileAccesso As String
    Dim localfile As String
    Dim comando As String
    Dim Esito As Long
    Dim canale As Integer
    Dim WshShell As Object

    On Error GoTo errore

    ' Scelta del profilo: la decide il programma (ProfiloFtpApplicativo, nel
    ' modulo di costanti di DBMaster o di DBMeeting). Se torna vuota non si
    ' carica nulla e "motivo" spiega perche'.
    profilo = ProfiloFtpApplicativo(motivo)
    If Len(profilo) = 0 Then
        MsgBox motivo & vbCrLf & "Il file non e' stato caricato.", vbExclamation, "Pubblicazione risultati"
        Exit Sub
    End If

    If Not LeggiCredenzialiFtp(profilo, server, utente, password, cartellaRemota) Then
        MsgBox "Credenziali FTP del profilo " & profilo & " non configurate." & vbCrLf & _
               "Il file non e' stato caricato.", vbExclamation, "Pubblicazione risultati"
        Exit Sub
    End If

    localfile = Percorso & NomeFile
    If Dir(Percorso & "ftplog.txt") <> "" Then Kill Percorso & "ftplog.txt"

    ' File di accesso temporaneo per ncftpput (host/user/pass), letto solo da ncftpput.
    fileAccesso = Environ$("TEMP") & "\ftp_" & Format$(Now, "hhnnss") & "_" & CLng(Rnd * 100000) & ".cfg"
    canale = FreeFile
    Open fileAccesso For Output As #canale
    Print #canale, "host " & server
    Print #canale, "user " & utente
    Print #canale, "pass " & password
    Close #canale
    password = vbNullString

    comando = """" & PercorsoDatabase & "ncftpput.exe"" -f """ & fileAccesso & """ " & _
              cartellaRemota & " """ & localfile & """"
    Set WshShell = CreateObject("WScript.Shell")
    Esito = WshShell.Run(comando, 7, True)

    If Esito = 0 Then
        If flagMsgSuccess = 0 Then MsgBox "Caricamento completato", vbInformation
    Else
        MsgBox "Errore FTP (codice " & Esito & ") durante il caricamento di " & NomeFile, vbExclamation
    End If

FineUpload:
    On Error Resume Next
    If canale <> 0 Then Close #canale
    If Len(fileAccesso) > 0 Then If Dir(fileAccesso) <> "" Then Kill fileAccesso
    Set WshShell = Nothing
    Exit Sub

errore:
    MsgBox "Pubblicazione FTP interrotta: " & Err.Description, vbExclamation
    Resume FineUpload
End Sub

' -----------------------------------------------------------------------------
' UploadFTPElenco  (aggiunta il 19/12/2026 per la pubblicazione risultati v2)
'   Come UploadFTP, ma:
'   - carica PIU' file della stessa cartella locale con un solo collegamento
'     (ncftpput accetta un elenco di file);
'   - li mette in una SOTTOCARTELLA della cartella remota del profilo
'     (es. "dbmeeting/livorno-12-12-2026"), creandola se manca (opzione -m
'     di ncftpput, che crea anche le cartelle intermedie);
'   - non mostra messaggi se silenzioso = True: l'esito torna come valore
'     (True = caricato) e il motivo dell'eventuale errore in "motivo".
'   UploadFTP resta com'era: le pagine classiche continuano a usare quella.
'
'   Parametri
'     Percorso            cartella locale dei file, con "\" finale
'     NomiFile            un nome (String) oppure un elenco (Array di nomi)
'     SottoCartellaRemota "" = cartella remota del profilo; altrimenti percorso
'                         relativo a quella, con "/" (es. "dbmeeting/asset")
'     silenzioso          True = nessun MsgBox
'     motivo              (uscita) descrizione dell'errore
' -----------------------------------------------------------------------------
Public Function UploadFTPElenco(ByVal Percorso As String, ByVal nomiFile As Variant, _
                                Optional ByVal SottoCartellaRemota As String = "", _
                                Optional ByVal silenzioso As Boolean = False, _
                                Optional ByRef motivo As String = "") As Boolean
    Dim profilo As String
    Dim server As String, utente As String, password As String, cartellaRemota As String
    Dim fileAccesso As String
    Dim ElencoFile As String
    Dim comando As String
    Dim Esito As Long
    Dim canale As Integer
    Dim WshShell As Object
    Dim voce As Variant

    On Error GoTo errore
    motivo = ""

    profilo = ProfiloFtpApplicativo(motivo)
    If Len(profilo) = 0 Then GoTo fallito
    If Not LeggiCredenzialiFtp(profilo, server, utente, password, cartellaRemota) Then
        motivo = "Credenziali FTP del profilo " & profilo & " non configurate."
        GoTo fallito
    End If

    ' elenco dei file locali tra virgolette (controllo che esistano)
    If IsArray(nomiFile) Then
        For Each voce In nomiFile
            If Len(voce) > 0 Then
                If Dir(Percorso & voce) = "" Then motivo = "File non trovato: " & Percorso & voce: GoTo fallito
                ElencoFile = ElencoFile & " """ & Percorso & voce & """"
            End If
        Next voce
    Else
        If Dir(Percorso & nomiFile) = "" Then motivo = "File non trovato: " & Percorso & nomiFile: GoTo fallito
        ElencoFile = " """ & Percorso & nomiFile & """"
    End If
    If Len(ElencoFile) = 0 Then motivo = "Nessun file da caricare.": GoTo fallito

    ' cartella remota = cartella del profilo + sottocartella
    If Len(SottoCartellaRemota) > 0 Then
        If Len(cartellaRemota) = 0 Then cartellaRemota = "/"
        If Right$(cartellaRemota, 1) <> "/" Then cartellaRemota = cartellaRemota & "/"
        cartellaRemota = cartellaRemota & SottoCartellaRemota
    ElseIf Len(cartellaRemota) = 0 Then
        cartellaRemota = "/"
    End If

    ' File di accesso temporaneo per ncftpput (host/user/pass), letto solo da ncftpput.
    fileAccesso = Environ$("TEMP") & "\ftp_" & Format$(Now, "hhnnss") & "_" & CLng(Rnd * 100000) & ".cfg"
    canale = FreeFile
    Open fileAccesso For Output As #canale
    Print #canale, "host " & server
    Print #canale, "user " & utente
    Print #canale, "pass " & password
    Close #canale
    canale = 0
    password = vbNullString

    comando = """" & PercorsoDatabase & "ncftpput.exe"" -f """ & fileAccesso & """" & _
              IIf(Len(SottoCartellaRemota) > 0, " -m", "") & " """ & cartellaRemota & """" & ElencoFile
    Set WshShell = CreateObject("WScript.Shell")
    Esito = WshShell.Run(comando, 7, True)            ' 7 = finestra ridotta, True = aspetta la fine
    If Esito <> 0 Then
        motivo = "Errore FTP (codice ncftpput " & Esito & ") caricando in " & cartellaRemota
        GoTo fallito
    End If
    UploadFTPElenco = True

Fine:
    On Error Resume Next
    If canale <> 0 Then Close #canale
    If Len(fileAccesso) > 0 Then If Dir(fileAccesso) <> "" Then Kill fileAccesso
    Set WshShell = Nothing
    Exit Function

fallito:
    If Not silenzioso Then MsgBox motivo & vbCrLf & "Il file non e' stato caricato.", vbExclamation, "Pubblicazione risultati"
    GoTo Fine

errore:
    motivo = "Pubblicazione FTP interrotta: " & Err.Description
    Resume fallito
End Function

' -----------------------------------------------------------------------------
' ScaricaFTPElenco  (aggiunta il 27/12/2026 per la pubblicazione risultati v2)
'   Legge uno o piu' file dal sito, con le stesse credenziali e la stessa
'   cartella di UploadFTPElenco, e li mette in cartellaLocale con lo stesso
'   nome. Nessun messaggio a video.
'   Un file che sul sito non esiste NON e' un errore: semplicemente non entra in
'   "scaricati" (es. la prima pubblicazione di una manifestazione).
'
'   Parametri
'     SottoCartellaRemota  come in UploadFTPElenco, es. "dbmeeting/livorno-12-12-2026"
'     nomiFile             Array di nomi
'     cartellaLocale       deve esistere, con "\" finale
'     scaricati            (uscita) dizionario con i nomi dei file ricevuti
'     motivo               (uscita) descrizione dell'errore
'   Restituisce False se il sito non risponde, rifiuta l'accesso o la rete cade:
'   in quel caso non ci si deve fidare di cio' che e' stato scaricato.
' -----------------------------------------------------------------------------
Public Function ScaricaFTPElenco(ByVal SottoCartellaRemota As String, ByVal nomiFile As Variant, _
                                 ByVal cartellaLocale As String, ByRef scaricati As Object, _
                                 Optional ByRef motivo As String = "") As Boolean
    Const ERR_RISPOSTA_SERVER As Long = 12003      ' il server ha risposto con un errore (testo in NetRisposta)
    Const FTP_PASSIVO As Long = &H8000000          ' collegamento passivo, come ncftpput
    Const FTP_BINARIO_FRESCO As Long = &H80000002  ' copia esatta, senza usare la memoria di Windows
    Dim profilo As String, server As String, utente As String, password As String, cartellaRemota As String
    Dim voce As Variant, modo As Integer, Codice As Long, risposta As String, riuscito As Boolean
    #If VBA7 Then
        Dim hNet As LongPtr, hFtp As LongPtr
    #Else
        Dim hNet As Long, hFtp As Long
    #End If

    On Error GoTo errore
    motivo = ""
    Set scaricati = CreateObject("Scripting.Dictionary")

    profilo = ProfiloFtpApplicativo(motivo)
    If Len(profilo) = 0 Then Exit Function
    If Not LeggiCredenzialiFtp(profilo, server, utente, password, cartellaRemota) Then
        motivo = "Credenziali FTP del profilo " & profilo & " non configurate."
        Exit Function
    End If
    If Len(cartellaRemota) = 0 Then cartellaRemota = "/"
    If Right$(cartellaRemota, 1) <> "/" Then cartellaRemota = cartellaRemota & "/"
    cartellaRemota = cartellaRemota & SottoCartellaRemota & "/"

    hNet = NetApri("Risultati", 1, vbNullString, vbNullString, 0)     ' 1 = collegamento diretto
    If hNet = 0 Then motivo = "Collegamento a Internet non disponibile.": GoTo Fine
    NetOpzione hNet, 2, 15000, 4                   ' attesa massima per collegarsi (millisecondi)
    NetOpzione hNet, 3, 1, 4                       ' un solo tentativo
    NetOpzione hNet, 6, 20000, 4                   ' attesa massima per ricevere

    ' prima in modo passivo, poi (se non riesce) in modo attivo, come ncftpput
    For modo = 1 To 2
        riuscito = False
        Codice = 0: risposta = ""
        scaricati.RemoveAll
        hFtp = NetCollega(hNet, server, 21, utente, password, 1, IIf(modo = 1, FTP_PASSIVO, 0&), 0)
        If hFtp = 0 Then
            Codice = Err.LastDllError
            If Codice = ERR_RISPOSTA_SERVER Then risposta = TestoRispostaFtp()
        Else
            riuscito = True
            For Each voce In nomiFile
                If NetScarica(hFtp, cartellaRemota & voce, cartellaLocale & voce, 0, 128, FTP_BINARIO_FRESCO, 0) <> 0 Then
                    scaricati(CStr(voce)) = True
                Else
                    Codice = Err.LastDllError
                    risposta = ""
                    If Codice = ERR_RISPOSTA_SERVER Then risposta = TestoRispostaFtp()
                    If Dir(cartellaLocale & voce) <> "" Then Kill cartellaLocale & voce     ' resto incompleto
                    ' 550 = il file (o la cartella) non c'e': si passa al successivo
                    If InStr(risposta, "550") = 0 Then riuscito = False: Exit For
                End If
            Next voce
            NetChiudi hFtp
            hFtp = 0
        End If
        If riuscito Then Exit For
    Next modo

    If riuscito Then
        ScaricaFTPElenco = True
    Else
        motivo = "Lettura dal sito non riuscita (codice " & Codice & ")." & _
                 IIf(Len(risposta) > 0, " " & Left$(Replace(Replace(risposta, vbCr, " "), vbLf, " "), 200), "")
    End If

Fine:
    On Error Resume Next
    password = vbNullString
    If hFtp <> 0 Then NetChiudi hFtp
    If hNet <> 0 Then NetChiudi hNet
    Exit Function

errore:
    motivo = "Lettura dal sito interrotta: " & Err.Description
    Resume Fine
End Function

' Ultima risposta scritta dal server FTP (es. "550 The system cannot find the file").
Private Function TestoRispostaFtp() As String
    Dim Testo As String, lunghezza As Long, Codice As Long
    lunghezza = 4096
    Testo = String$(lunghezza, vbNullChar)
    If NetRisposta(Codice, Testo, lunghezza) <> 0 Then TestoRispostaFtp = Left$(Testo, lunghezza)
End Function

' ----------------------------- funzioni interne ------------------------------

Private Function EsisteTabellaConfig() As Boolean
    Dim db As Object, td As Object
    Set db = CurrentDb          ' database in variabile: evita l'errore DAO 3420
    For Each td In db.TableDefs
        If StrComp(td.Name, CF_TABELLA, vbTextCompare) = 0 Then
            EsisteTabellaConfig = (Len(td.Connect) = 0)   ' deve essere locale, non collegata
            Exit Function
        End If
    Next
End Function

Private Sub CreaTabellaConfig()
    If EsisteTabellaConfig() Then Exit Sub
    CurrentDb.Execute "CREATE TABLE [" & CF_TABELLA & "] (" & _
        "[Profilo] TEXT(20) CONSTRAINT PK_ConfigFtp PRIMARY KEY, " & _
        "[Server] TEXT(120), [Utente] TEXT(120), " & _
        "[PasswordCifrata] MEMO, [CartellaRemota] TEXT(255))", CF_dbFailOnError
End Sub

Private Function cifra(ByVal Testo As String) As String
    Dim dati() As Byte
    If Len(Testo) = 0 Then Exit Function
    dati = Testo                       ' byte Unicode della stringa
    dati = TrasformaAes(dati, True)
    cifra = ABase64(dati)
End Function

Private Function Decifra(ByVal testoBase64 As String) As String
    Dim dati() As Byte
    If Len(testoBase64) = 0 Then Exit Function
    dati = DaBase64(testoBase64)
    dati = TrasformaAes(dati, False)
    Decifra = dati
End Function

' Cifra o decifra con AES-256; la chiave e' lo SHA-256 di FraseOscuramento().
Private Function TrasformaAes(ByRef dati() As Byte, ByVal cifra As Boolean) As Byte()
#If VBA7 Then
    Dim hProv As LongPtr, hHash As LongPtr, hKey As LongPtr
#Else
    Dim hProv As Long, hHash As Long, hKey As Long
#End If
    Dim frase() As Byte, buffer() As Byte
    Dim lunghezza As Long, capienza As Long

    On Error GoTo Fine
    If CryptAcquireContext(hProv, 0, 0, PROV_RSA_AES, CRYPT_VERIFYCONTEXT) = 0 Then
        Err.Raise vbObjectError + 2101, "modCredenzialiFtp", "CryptoAPI non disponibile."
    End If
    frase = FraseOscuramento()
    If CryptCreateHash(hProv, CALG_SHA_256, 0, 0, hHash) = 0 Then Err.Raise vbObjectError + 2102, , "Hash non creato."
    If CryptHashData(hHash, frase(0), UBound(frase) + 1, 0) = 0 Then Err.Raise vbObjectError + 2103, , "Hash non calcolato."
    If CryptDeriveKey(hProv, CALG_AES_256, hHash, LUNGHEZZA_CHIAVE_256, hKey) = 0 Then Err.Raise vbObjectError + 2104, , "Chiave non derivata."

    lunghezza = UBound(dati) + 1
    capienza = lunghezza + 32          ' spazio per il riempimento del blocco AES
    ReDim buffer(0 To capienza - 1)
    CopiaByte dati, buffer, lunghezza
    If cifra Then
        If CryptEncrypt(hKey, 0, 1, 0, buffer(0), lunghezza, capienza) = 0 Then Err.Raise vbObjectError + 2105, , "Cifratura non riuscita."
    Else
        If CryptDecrypt(hKey, 0, 1, 0, buffer(0), lunghezza) = 0 Then Err.Raise vbObjectError + 2106, , "Decifratura non riuscita (frase cambiata o dato rovinato)."
    End If
    ReDim Preserve buffer(0 To lunghezza - 1)
    TrasformaAes = buffer

Fine:
    Dim Numero As Long, Descrizione As String
    Numero = Err.Number: Descrizione = Err.Description
    If hKey <> 0 Then CryptDestroyKey hKey
    If hHash <> 0 Then CryptDestroyHash hHash
    If hProv <> 0 Then CryptReleaseContext hProv, 0
    If Numero <> 0 Then Err.Raise Numero, "modCredenzialiFtp", Descrizione
End Function

Private Sub CopiaByte(ByRef sorgente() As Byte, ByRef destinazione() As Byte, ByVal quanti As Long)
    Dim i As Long
    For i = 0 To quanti - 1
        destinazione(i) = sorgente(i)
    Next
End Sub

Private Function ABase64(ByRef dati() As Byte) As String
    Dim nodo As Object
    Set nodo = CreateObject("MSXML2.DOMDocument").createElement("b64")
    nodo.DataType = "bin.base64"
    nodo.nodeTypedValue = dati
    ABase64 = Replace(Replace(nodo.Text, vbLf, ""), vbCr, "")
End Function

Private Function DaBase64(ByVal Testo As String) As Byte()
    Dim nodo As Object
    Set nodo = CreateObject("MSXML2.DOMDocument").createElement("b64")
    nodo.DataType = "bin.base64"
    nodo.Text = Testo
    DaBase64 = nodo.nodeTypedValue
End Function
