Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database
Option Explicit
Dim fb As OPENFILENAME
Sub CollegaTabelleImportaMeeting(NomeFileDati As String)
    DoCmd.Hourglass True
    Dim rcsTabelle As Object
    Set rcsTabelle = CreateObject("ADODB.Recordset")   ' late binding (era: As New ADODB.Recordset)
    Dim db As Object
    rcsTabelle.Open "TabelleImportaMeeting", CurrentProject.Connection

    Set db = CurrentDb
    Do Until rcsTabelle.EOF
        On Error Resume Next
        db.TableDefs.Delete (rcsTabelle!NomeTabellaImp)
        ConnectOutput CurrentDb, rcsTabelle!NomeTabellaImp, _
        ";DATABASE=" & NomeFileDati, _
        rcsTabelle!nomeTabella
        rcsTabelle.MoveNext
    Loop
    DoCmd.Hourglass False
End Sub
Sub SCollegaTabelleImportaMeeting()
    Dim rcsTabelle As Object
    Set rcsTabelle = CreateObject("ADODB.Recordset")   ' late binding (era: As New ADODB.Recordset)
    rcsTabelle.Open "TabelleImportaMeeting", CurrentProject.Connection
    Do Until rcsTabelle.EOF
        On Error Resume Next
        CurrentDb.TableDefs.Delete (rcsTabelle!NomeTabellaImp)
        rcsTabelle.MoveNext
    Loop
End Sub
Sub ImportaLocalità()
    DoCmd.SetWarnings False
    'importo la località
    DoCmd.OpenQuery ("cmdImportaLocalità")
    'aggiorno contatori per località esistenti
    DoCmd.OpenQuery ("cmdAggLocalitàEsistentiIM")
    'aggiorno idlocalità in LocalitàImp
    CurrentDb.Execute ("UPDATE Località INNER JOIN LocalitàImp ON Località.IdLocalitàOld = LocalitàImp.IdLocalità SET LocalitàImp.IdLocalità = Località!IdLocalità")
    'importo LocalitaTurni
    AccodaSenzaGruppo "LocalitàTurni"
    'importo garelocalità
    DoCmd.OpenQuery ("cmdImpGareLocalitàIM")
    'aggiorno l'idgaralocalitàold nella tabella GareLocalità per le gare uguali
    DoCmd.OpenQuery ("cmdAggGareLocalitàIM")
    'aggiorno l'idgaralocalità della tabella GareLocalitàImp
    CurrentDb.Execute ("UPDATE GareLocalitàImp INNER JOIN GareLocalità ON GareLocalitàImp.IdgaraLocalità = GareLocalità.IdGaraLocalitàOld SET GareLocalitàImp.IdgaraLocalità = GareLocalità!IdGaraLocalità, GareLocalità.Id = [GareLocalità]![IdGaraLocalità]")
    'aggiorno l'id in caso di corrispondenza con idgaralocalità della tabella GareLocalitàImp
    'CurrentDb.Execute ("UPDATE GareLocalità INNER JOIN GareLocalitàImp ON GareLocalità.IdGaraLocalitàOld = GareLocalitàImp.Id SET GareLocalitàImp.Id = GareLocalità!IdGaraLocalità, GareLocalità.Id = GareLocalità!IdGaraLocalità")
    'Dim rs As New ADODB.Recordset
    'rs.Open ("select * from LocalitàImp"), CurrentProject.Connection, adOpenForwardOnly
    'Call AggiornaIdGareComuni(rs!IdLocalità)
    'rs.Close
    'Set rs = Nothing
    'aggiorno l'idgaralocalità della tabella MeetingIscrizioniImp
    CurrentDb.Execute ("UPDATE MeetingIscrizioniImp INNER JOIN GareLocalità ON MeetingIscrizioniImp.IdgaraLocalità = GareLocalità.IdGaraLocalitàOld SET MeetingIscrizioniImp.IdgaraLocalità = GareLocalità!IdGaraLocalità")
    'aggiorno l'idgaralocalità della tabella PassaggiImp
    CurrentDb.Execute ("UPDATE PassaggiImp INNER JOIN GareLocalità ON PassaggiImp.IdgaraLocalità = GareLocalità.IdGaraLocalitàOld SET PassaggiImp.IdgaraLocalità = GareLocalità!IdGaraLocalità")
    'aggiorno l'idgaralocalità della tabella StaffetteImp
    CurrentDb.Execute ("UPDATE StaffetteImp INNER JOIN GareLocalità ON StaffetteImp.IdgaraLocalità = GareLocalità.IdGaraLocalitàOld SET StaffetteImp.IdgaraLocalità = GareLocalità!IdGaraLocalità")
    'aggiorno l'idgaralocalità della tabella StaffettaAtletiIscrittiImp
    CurrentDb.Execute ("UPDATE StaffettaAtletiIscrittiImp INNER JOIN GareLocalità ON StaffettaAtletiIscrittiImp.IdgaraLocalità = GareLocalità.IdGaraLocalitàOld SET StaffettaAtletiIscrittiImp.IdgaraLocalità = GareLocalità!IdGaraLocalità")
End Sub
Sub ImportaSocietà()
    Dim RcsSocietàImp As Object
    Set RcsSocietàImp = CreateObject("ADODB.Recordset")   ' late binding (era: As New ADODB.Recordset)
    Dim PrefissoCodice As String
    Dim IdProvvisorio As String

    PrefissoCodice = ""
    IdProvvisorio = Forms!Parametri!IdProvvisorio

    DoCmd.SetWarnings False
    RcsSocietàImp.Open "SELECT SocietàImp.* FROM SocietàImp WHERE SocietàImp.Aggiungere=Yes", CurrentProject.Connection
    If Not RcsSocietàImp.EOF Then
        Dim RcsSocietà As Object
        Set RcsSocietà = CreateObject("ADODB.Recordset")   ' late binding (era: As New ADODB.Recordset)
        Dim Differenza As Integer

        RcsSocietà.Open "Società", CurrentProject.Connection, adOpenKeyset, adLockOptimistic
        Do Until RcsSocietàImp.EOF
            RcsSocietà.AddNew
            RcsSocietà!CodSocietà = IdProvvisorio & RcsSocietà!IdSocietà
            RcsSocietà!CodSocietàOld = RcsSocietàImp!CodSocietà
            RcsSocietà!Società = RcsSocietàImp!Società
            RcsSocietà!Indirizzo = RcsSocietàImp!Indirizzo
            RcsSocietà!Telefono1 = RcsSocietàImp!Telefono1
            RcsSocietà!Telefono2 = RcsSocietàImp!Telefono2
            RcsSocietà!Fax = RcsSocietàImp!Fax
            RcsSocietà!Email = RcsSocietàImp!Email
            RcsSocietà!Cap = RcsSocietàImp!Cap
            RcsSocietà!Città = RcsSocietàImp!Città
            'RcsSocietà!Responsabile = RcsSocietàImp!Responsabile
            RcsSocietà!Regione = RcsSocietàImp!Regione
            RcsSocietà!CodRegSocietà = RcsSocietàImp!Regione
            RcsSocietà!IntestazioneRicevute = RcsSocietàImp!IntestazioneRicevute
            RcsSocietà.Update
            RcsSocietàImp.MoveNext
        Loop
        RcsSocietà.Close
    End If
    RcsSocietàImp.Close
    'Aggiorno descrizione società da importare con quella corrispondente nell'archivio ricevente
    CurrentDb.Execute ("UPDATE SocietàImp SET SocietàImp.Società = [SocietàImp]![SocietàNew] WHERE SocietàImp.Aggiungere=No and not IsNull(SocietàImp.SocietàNew)")
    'aggiorno codice società da importare con il codice della tabella società dell'archivio ricevente (per quelle corrispondenti)
    CurrentDb.Execute ("UPDATE Società INNER JOIN SocietàImp ON Società.Società = SocietàImp.Società SET SocietàImp.CodSocietà = Società!CodSocietà")
    'aggiorno meetingatletiimp con i nuovi codici società
    CurrentDb.Execute ("UPDATE MeetingAtletiImp INNER JOIN SocietàImp ON MeetingAtletiImp.CodSocietà = SocietàImp.CodSocietàOld SET MeetingAtletiImp.CodSocietà = SocietàImp!CodSocietà")
    'aggiorno staffetteimp con i nuovi codici società
    CurrentDb.Execute ("UPDATE StaffetteImp INNER JOIN SocietàImp ON StaffetteImp.CodSocietà = SocietàImp.CodSocietàOld SET StaffetteImp.CodSocietà = SocietàImp!CodSocietà")
End Sub
Sub ImportaAtleti()
    Dim PrefissoCodice As String
    Dim IdProvvisorio As String
    Dim cmdAggCodiciAtletaImp
    Dim risposta As Integer

    risposta = AggAccentoAtleti("MeetingAtletiImp")
    If Forms!inizio!Comitato <> "FIN" Then
        CurrentDb.Execute "UPDATE StaffetteImp INNER JOIN MeetingAtletiImp ON StaffetteImp.CodiceAtleta1 = MeetingAtletiImp.CodiceAtleta SET StaffetteImp.CodiceAtleta1 = ""Y"" & [MeetingAtletiImp]![IdAtleta]"
        CurrentDb.Execute "UPDATE StaffetteImp INNER JOIN MeetingAtletiImp ON StaffetteImp.CodiceAtleta2 = MeetingAtletiImp.CodiceAtleta SET StaffetteImp.CodiceAtleta2 = ""Y"" & [MeetingAtletiImp]![IdAtleta]"
        CurrentDb.Execute "UPDATE StaffetteImp INNER JOIN MeetingAtletiImp ON StaffetteImp.CodiceAtleta3 = MeetingAtletiImp.CodiceAtleta SET StaffetteImp.CodiceAtleta3 = ""Y"" & [MeetingAtletiImp]![IdAtleta]"
        CurrentDb.Execute "UPDATE StaffetteImp INNER JOIN MeetingAtletiImp ON StaffetteImp.CodiceAtleta4 = MeetingAtletiImp.CodiceAtleta SET StaffetteImp.CodiceAtleta4 = ""Y"" & [MeetingAtletiImp]![IdAtleta]"
    Else
        CurrentDb.Execute "UPDATE StaffetteImp INNER JOIN MeetingAtletiImp ON StaffetteImp.CodiceAtleta1 = MeetingAtletiImp.CodiceAtleta SET StaffetteImp.CodiceAtleta1 = ""Y"" & [MeetingAtletiImp]![IdAtleta] WHERE StaffetteImp.CodiceAtleta1 Like ""x*"""
        CurrentDb.Execute "UPDATE StaffetteImp INNER JOIN MeetingAtletiImp ON StaffetteImp.CodiceAtleta2 = MeetingAtletiImp.CodiceAtleta SET StaffetteImp.CodiceAtleta2 = ""Y"" & [MeetingAtletiImp]![IdAtleta] WHERE StaffetteImp.CodiceAtleta2 Like ""x*"""
        CurrentDb.Execute "UPDATE StaffetteImp INNER JOIN MeetingAtletiImp ON StaffetteImp.CodiceAtleta3 = MeetingAtletiImp.CodiceAtleta SET StaffetteImp.CodiceAtleta3 = ""Y"" & [MeetingAtletiImp]![IdAtleta] WHERE StaffetteImp.CodiceAtleta3 Like ""x*"""
        CurrentDb.Execute "UPDATE StaffetteImp INNER JOIN MeetingAtletiImp ON StaffetteImp.CodiceAtleta4 = MeetingAtletiImp.CodiceAtleta SET StaffetteImp.CodiceAtleta4 = ""Y"" & [MeetingAtletiImp]![IdAtleta] WHERE StaffetteImp.CodiceAtleta4 Like ""x*"""
    End If

    cmdAggCodiciAtletaImp = "UPDATE (MeetingAtletiImp INNER JOIN MeetingIscrittiImp ON MeetingAtletiImp.CodiceAtleta " & _
        "= MeetingIscrittiImp.CodiceAtleta) INNER JOIN MeetingIscrizioniImp ON MeetingIscrittiImp.CodiceAtleta = " & _
        "MeetingIscrizioniImp.CodiceAtleta SET MeetingAtletiImp.CodiceAtleta = ""Y"" & [MeetingAtletiImp!IdAtleta], " & _
        "MeetingAtletiImp.CodiceAtletaOld = ""Y"" & [MeetingAtletiImp!IdAtleta], " & _
        "MeetingIscrittiImp.CodiceAtleta = ""Y"" & [MeetingAtletiImp!IdAtleta], " & _
        "MeetingIscrizioniImp.CodiceAtleta = ""Y"" & [MeetingAtletiImp!IdAtleta]"

    PrefissoCodice = ""
    IdProvvisorio = Forms!Parametri!IdProvvisorio
    If Forms!inizio!Comitato = "FIN" Then
        cmdAggCodiciAtletaImp = cmdAggCodiciAtletaImp & " WHERE MeetingAtletiImp.CodiceAtleta Like ""x*"""
    End If
    CurrentDb.Execute cmdAggCodiciAtletaImp
    'reset codiceatletaold nella tabella atleti
    CurrentDb.Execute ("UPDATE MeetingAtleti SET MeetingAtleti.CodiceAtletaOld = Null")
    'reset e successivo aggiornamento codici incongruenti Atleti importati
    'CurrentDb.Execute ("UPDATE MeetingAtletiImp SET MeetingAtletiImp.CodiceIncongruente = Null")
    'DoCmd.OpenQuery ("cmdAggIncongruentiIM")
    'aggiorna campo codicaatletaold per atleti corrispondenti e non doppioni
    DoCmd.OpenQuery ("cmdAggCodiciAtletaOldIM")
    'If Forms!Inizio!Comitato = "FIN" Then
        'DoCmd.OpenQuery "cmdAggCodiciAtletaOldIMCodUguali"
    'End If
    'importo atleti inesistenti ed aggiorno il codice provvisorio
    DoCmd.OpenQuery ("cmdImportaAtletiIM")
    Call AggiornaSenzaCodice(IdProvvisorio)
    'aggiorna codice società fittizio atleti esistenti e corrispondenti in atletiimp
    DoCmd.OpenQuery "cmdAggCodSocietàFittizioAtletiIM"
    'old - se corrisponde il codice atleta aggiorna il codice società deli atletiimp con i codici società degli atleti esistenti
    'DoCmd.OpenQuery ("cmdAggCodSocAtletiIM")
    'DoCmd.OpenQuery ("cmdAggCodSocietàiAtletaIM")
    'aggiorna CodiceAtleta nella tabella MeetinAtletiImp
    CurrentDb.Execute ("UPDATE MeetingAtleti INNER JOIN MeetingAtletiImp ON MeetingAtleti.CodiceAtletaOld = MeetingAtletiImp.CodiceAtleta SET MeetingAtletiImp.CodiceAtleta = MeetingAtleti!CodiceAtleta")
    'cancello da meetingiscrittiImp gli atleti da non importare (società non corrispondente e non aggiornata in importazione)
    CurrentDb.Execute ("DELETE MeetingAtleti.CodiceAtletaOld, MeetingIscrittiImp.* FROM MeetingIscrittiImp LEFT JOIN MeetingAtleti ON MeetingIscrittiImp.CodiceAtleta = MeetingAtleti.CodiceAtletaOld WHERE MeetingAtleti.CodiceAtletaOld Is Null")
    'aggiorna campo codiceatleta nella tabella meetingiscrittiImp
    CurrentDb.Execute ("UPDATE MeetingAtleti INNER JOIN MeetingIscrittiImp ON MeetingAtleti.CodiceAtletaOld = MeetingIscrittiImp.CodiceAtleta SET MeetingIscrittiImp.CodiceAtleta = MeetingAtleti!CodiceAtleta")
    'aggiorna campo codiceatleta nella tabella meetingiscrizioniImp
    CurrentDb.Execute ("UPDATE MeetingAtleti INNER JOIN MeetingIscrizioniImp ON MeetingAtleti.CodiceAtletaOld = MeetingIscrizioniImp.CodiceAtleta SET MeetingIscrizioniImp.CodiceAtleta = MeetingAtleti!CodiceAtleta")
End Sub
Sub ImportaAtletiFIN()
    Dim PrefissoCodice As String
    Dim IdProvvisorio As String
    PrefissoCodice = ""
    IdProvvisorio = Forms!Parametri!IdProvvisorio
    'reset codiceatletaold nella tabella atleti
    CurrentDb.Execute ("UPDATE MeetingAtleti SET MeetingAtleti.CodiceAtletaOld = Null")
    DoCmd.OpenQuery ("cmdImportaAtletiIM")
    Call AggiornaSenzaCodice(IdProvvisorio)
    'aggiorna campo codicaatletaold per atleti corrispondenti e non doppioni
    DoCmd.OpenQuery ("cmdAggCodiciAtletaOldIM")
    DoCmd.OpenQuery "cmdAggCodiciAtletaOldIMCodUguali"
    'aggiorna codice società fittizio atleti esistenti e corrispondenti in atletiimp
    DoCmd.OpenQuery "cmdAggCodSocietàFittizioAtletiIM"
    'old - se corrisponde il codice atleta aggiorna il codice società deli atletiimp con i codici società degli atleti esistenti
    'DoCmd.OpenQuery ("cmdAggCodSocAtletiIM")
    'DoCmd.OpenQuery ("cmdAggCodSocietàiAtletaIM")
    'aggiorna CodiceAtleta nella tabella MeetinAtletiImp
    CurrentDb.Execute ("UPDATE MeetingAtleti INNER JOIN MeetingAtletiImp ON MeetingAtleti.CodiceAtletaOld = MeetingAtletiImp.CodiceAtleta SET MeetingAtletiImp.CodiceAtleta = [MeetingAtleti]![CodiceAtleta]")
    'cancello da meetingiscrittiImp gli atleti da non importare (società non corrispondente e non aggiornata in importazione)
    CurrentDb.Execute ("DELETE MeetingAtleti.CodiceAtletaOld, MeetingIscrittiImp.* FROM MeetingIscrittiImp LEFT JOIN MeetingAtleti ON MeetingIscrittiImp.CodiceAtleta = MeetingAtleti.CodiceAtletaOld WHERE MeetingAtleti.CodiceAtletaOld Is Null")
    'aggiorna campo codiceatleta nella tabella meetingiscrittiImp
    CurrentDb.Execute ("UPDATE MeetingAtleti INNER JOIN MeetingIscrittiImp ON MeetingAtleti.CodiceAtletaOld = MeetingIscrittiImp.CodiceAtleta SET MeetingIscrittiImp.CodiceAtleta = MeetingAtleti!CodiceAtleta")
    'aggiorna campo codiceatleta nella tabella meetingiscrizioniImp
    CurrentDb.Execute ("UPDATE MeetingAtleti INNER JOIN MeetingIscrizioniImp ON MeetingAtleti.CodiceAtletaOld = MeetingIscrizioniImp.CodiceAtleta SET MeetingIscrizioniImp.CodiceAtleta = MeetingAtleti!CodiceAtleta")
End Sub
Sub ImportaStaffette()
    Dim rcsStaffetteDel As Object
    Set rcsStaffetteDel = CreateObject("ADODB.Recordset")   ' late binding (era: As New ADODB.Recordset)
    Dim cmdTxt As String

    rcsStaffetteDel.Open "SELECT StaffetteImp.IdGaraLocalità, StaffetteImp.CodSocietà, StaffetteImp.CategoriaStaffetta, StaffetteImp.Sesso FROM StaffetteImp WHERE StaffetteImp.EsitoGara<>2", CurrentProject.Connection
    Do Until rcsStaffetteDel.EOF
        'elimino staffette corrispondenti a quelle da importare (escluso quelle assenti)
        cmdTxt = cmdTxt & "DELETE  Staffette.* From Staffette WHERE Staffette.IdGaraLocalità=" & rcsStaffetteDel!IdGaraLocalità
        cmdTxt = cmdTxt & " AND Staffette.CodSocietà='" & rcsStaffetteDel!CodSocietà & "'"
        cmdTxt = cmdTxt & " AND Staffette.CategoriaStaffetta = '" & rcsStaffetteDel!CategoriaStaffetta & "'"
        cmdTxt = cmdTxt & " AND Staffette.Sesso='" & rcsStaffetteDel!Sesso & "'"
        CurrentDb.Execute (cmdTxt)
        cmdTxt = ""
        rcsStaffetteDel.MoveNext
    Loop
    CurrentDb.Execute ("UPDATE StaffetteImp LEFT JOIN MeetingAtleti ON StaffetteImp.CodiceAtleta1 = MeetingAtleti.CodiceAtletaOld SET StaffetteImp.CodiceAtleta1 = ""000000"" WHERE MeetingAtleti.CodiceAtleta Is Null")
    CurrentDb.Execute ("UPDATE StaffetteImp LEFT JOIN MeetingAtleti ON StaffetteImp.CodiceAtleta2 = MeetingAtleti.CodiceAtletaOld SET StaffetteImp.CodiceAtleta2 = ""000000"" WHERE MeetingAtleti.CodiceAtleta Is Null")
    CurrentDb.Execute ("UPDATE StaffetteImp LEFT JOIN MeetingAtleti ON StaffetteImp.CodiceAtleta3 = MeetingAtleti.CodiceAtletaOld SET StaffetteImp.CodiceAtleta3 = ""000000"" WHERE MeetingAtleti.CodiceAtleta Is Null")
    CurrentDb.Execute ("UPDATE StaffetteImp LEFT JOIN MeetingAtleti ON StaffetteImp.CodiceAtleta4 = MeetingAtleti.CodiceAtletaOld SET StaffetteImp.CodiceAtleta4 = ""000000"" WHERE MeetingAtleti.CodiceAtleta Is Null")
    CurrentDb.Execute ("UPDATE MeetingAtleti INNER JOIN StaffetteImp ON MeetingAtleti.CodiceAtletaOld = StaffetteImp.CodiceAtleta1 SET StaffetteImp.CodiceAtleta1 = MeetingAtleti!CodiceAtleta WHERE StaffetteImp.CodiceAtleta1<>""000000""")
    CurrentDb.Execute ("UPDATE MeetingAtleti INNER JOIN StaffetteImp ON MeetingAtleti.CodiceAtletaOld = StaffetteImp.CodiceAtleta2 SET StaffetteImp.CodiceAtleta2 = MeetingAtleti!CodiceAtleta WHERE StaffetteImp.CodiceAtleta2<>""000000""")
    CurrentDb.Execute ("UPDATE MeetingAtleti INNER JOIN StaffetteImp ON MeetingAtleti.CodiceAtletaOld = StaffetteImp.CodiceAtleta3 SET StaffetteImp.CodiceAtleta3 = MeetingAtleti!CodiceAtleta WHERE StaffetteImp.CodiceAtleta3<>""000000""")
    CurrentDb.Execute ("UPDATE MeetingAtleti INNER JOIN StaffetteImp ON MeetingAtleti.CodiceAtletaOld = StaffetteImp.CodiceAtleta4 SET StaffetteImp.CodiceAtleta4 = MeetingAtleti!CodiceAtleta WHERE StaffetteImp.CodiceAtleta4<>""000000""")
    'importo staffette
    AccodaScambioIscrizioni CurrentDb, "Staffette", "StaffetteImp"

End Sub
Private Sub AccodaSenzaGruppo(ByVal tabella As String)
    Dim db As Object
    Dim origine As String
    Dim campo As Object
    Dim colonne As String

    Set db = CurrentDb
    origine = tabella & "Imp"
    For Each campo In db.TableDefs(origine).Fields
        If StrComp(campo.Name, "Gruppo", vbTextCompare) <> 0 Then
            If Len(colonne) > 0 Then colonne = colonne & ", "
            colonne = colonne & "[" & Replace(campo.Name, "]", "]]") & "]"
        End If
    Next
    db.Execute "INSERT INTO [" & tabella & "] (" & colonne & ") SELECT " & colonne & _
               " FROM [" & origine & "]", DbFailOnError
End Sub

Private Sub btnFile_Click()
On Error GoTo Err_btnFile_Click
    Dim risposta
    Dim FileOri As String

    FileOri = "Temp.mdb"
    If Not IsNull(Me.NomeFile) Then
        risposta = ShowFile(Me, fb, NomeFile)
    Else
        risposta = ShowFile(Me, fb, , "zip")
    End If
    If risposta <> 0 Then
        NomeFile = Left(fb.lpstrFile, InStr(fb.lpstrFile, vbNullChar) - 1)
    End If
    If Len(Me.NomeFile) > 0 Then
        If Right(NomeFile, 3) = "zip" Then
            Dim strDestinazione As String
            Dim fs As Object
            Set fs = CreateObject("scripting.FileSystemObject")
            strDestinazione = fs.GetParentFolderName(Me.NomeFile)
            risposta = DecomprimiZip(NomeFile, strDestinazione, FileOri)
            Set fs = Nothing
            If risposta <> "" Then
                Me.NomeFile = ""
                MsgBox "ATTENZIONE!!!" & vbCrLf & vbCrLf & "LA PROCEDURA DI DECOMPRESSIONE DEL FILE CONTENETE I DATI DI IMPORTAZIONE " & _
                "E' TERMINATA CON IL SEGUENTE ERRORE:" & vbCrLf & risposta & _
                "PROVARE CON LA DECOMPRESSIONE MANUALE (programma winzip) ED IMPORTARE IL FILE GIA' DECOMPRESSO", vbCritical, "ERRORE IMPORTAZIONE FILE ZIPPATO"
                Exit Sub
            End If
            Me.NomeFile = strDestinazione & "\" & FileOri
        End If
        Call CollegaTabelleImportaMeeting(Me.NomeFile)
        Dim Messaggio As String
        Dim rcsSocietàDiverse As Object
        Set rcsSocietàDiverse = CreateObject("ADODB.Recordset")   ' late binding (era: As New ADODB.Recordset)
        'aggiorno società con stessa denominazione e codice diverso
        CurrentDb.Execute ("UPDATE Società INNER JOIN SocietàImp ON Società.DescRicevuta = SocietàImp.DescRicevuta SET SocietàImp.CodSocietà = [Società]![CodSocietà], SocietàImp.Aggiungere = No WHERE Società.CodSocietà<>[SocietàImp]![CodSocietà]")
        'azzero il flag aggiungi su tabella societàimp nel caso di corrispondenza del codice che non deve essere fittizio
        CurrentDb.Execute ("UPDATE Società INNER JOIN SocietàImp ON Società.CodSocietà = SocietàImp.CodSocietà SET SocietàImp.Aggiungere = No WHERE Società.CodSocietà Not Like ""*x*""")
        'old - azzero il flag aggiungi su tabella societàimp nel caso di corrispondenza sia del codice che della denominazione
        'nuovamente aggiunto il 02 aprile 2007
        CurrentDb.Execute ("UPDATE Società INNER JOIN SocietàImp ON (Società.Società = SocietàImp.Società) AND (Società.CodSocietà = SocietàImp.CodSocietà) SET SocietàImp.Aggiungere = No")
        rcsSocietàDiverse.Open "qrySocietàDiverseIM", CurrentProject.Connection
        If Not rcsSocietàDiverse.EOF Then
            Messaggio = "ATTENZIONE!!!" & vbCrLf & vbCrLf & "Nei dati da importare ci sono delle Società inesistenti e/o da verificare." & vbCrLf
            Messaggio = Messaggio & "facendo click sull'apposito tasto sarà proposta una griglia dove effettuare la corretta associazione o decidere l'importazione(flag ""Aggiungere"")."
            MsgBox Format(Messaggio, ">"), vbInformation, "Società Non Corrispondenti"
            Me.VerificasOCIETà.Enabled = True
        Else
            Me.VerificasOCIETà.Enabled = False
        End If
        Set rcsSocietàDiverse = Nothing
    End If
exit_btnFile_Click:
    On Error Resume Next
    DoCmd.Hourglass False
    Exit Sub

Err_btnFile_Click:
    GestisciErrore "btnFile_Click"   ' revisione: messaggio + registro + ripristino avvisi (era: MsgBox Err.Description)
    Resume exit_btnFile_Click
End Sub

Private Sub Esci_Click()
    DoCmd.Close
End Sub
Private Sub Form_Close()
    Call SCollegaTabelleImportaMeeting
    Call ChiudiMaschera(Me.OpenArgs, Me.Name)
End Sub

Private Sub ImportaDati_Click()
On Error GoTo Err_ImportaDati_Click
    Dim NomeFileInserito As String
    Dim ImportazioneOK As String
    Dim ImportazioneConErrori As String
    Dim risposta As Integer
    Dim rcsScarti As Object
    Set rcsScarti = CreateObject("ADODB.Recordset")   ' late binding (era: As New ADODB.Recordset)
    Dim sqlTxt As String

    If NomeFile = "" Or IsNull(NomeFile) Then
        Beep
        MsgBox "E' NECESSARIO INSERIRE IL FILE DAL QUALE IMPORTARE I DATI", vbCritical, "Inserire Società"
        Exit Sub
    End If
    DoCmd.SetWarnings False

    Call ImportaLocalità
    Call ImportaSocietà
    Call ImportaAtleti

    'importo meetingiscritti
    AccodaSenzaGruppo "MeetingIscritti"
    'elimino iscrizioni che sono da importare (confronto escludendo le assenze)
    CurrentDb.Execute ("DELETE MeetingIscrizioniImp.EsitoGara, MeetingIscrizioni.* FROM MeetingIscrizioniImp INNER JOIN MeetingIscrizioni ON MeetingIscrizioniImp.IdGaraLocalità  = MeetingIscrizioni.IdGaraLocalità AND MeetingIscrizioniImp.CodiceAtleta = MeetingIscrizioni.CodiceAtleta WHERE(MeetingIscrizioniImp.EsitoGara)<>2")
    sqlTxt = "DELETE MeetingIscrizioni.*, MeetingIscrizioniImp.IdGaraLocalità, MeetingIscrizioniImp.CodiceAtleta, MeetingIscrizioni.EsitoGara"
    sqlTxt = sqlTxt & " FROM (MeetingIscrizioni LEFT JOIN MeetingIscrizioniImp ON (MeetingIscrizioni.IdGaraLocalità = MeetingIscrizioniImp.IdGaraLocalità) AND (MeetingIscrizioni.CodiceAtleta = MeetingIscrizioniImp.CodiceAtleta)) INNER JOIN GareLocalitàImp ON MeetingIscrizioni.IdGaraLocalità = GareLocalitàImp.IdgaraLocalità"
    sqlTxt = sqlTxt & " WHERE (((MeetingIscrizioniImp.IdgaraLocalità) Is Null) And ((MeetingIscrizioniImp.CodiceAtleta) Is Null) And ((MeetingIscrizioni.EsitoGara) = 2))"
    CurrentDb.Execute sqlTxt
    'importo meetingiscrizioni
    AccodaScambioIscrizioni CurrentDb, "MeetingIscrizioni", "MeetingIscrizioniImp"
    Call ImportaStaffette

    'importo quotapergara
    CurrentDb.Execute ("INSERT INTO QuotaPerGara SELECT QuotaPerGaraImp.* FROM QuotaPerGaraImp")
    'importo Punteggi
    CurrentDb.Execute ("INSERT INTO Punteggi  SELECT PunteggiImp.* FROM PunteggiImp")
    'importo PunteggiStaffette
    CurrentDb.Execute ("INSERT INTO PunteggiStaffette  SELECT PunteggiStaffetteImp.* FROM PunteggiStaffetteImp")
    'importo StaffettaAtletiIscritti
    CurrentDb.Execute ("INSERT INTO StaffettaAtletiIscritti SELECT StaffettaAtletiIscrittiImp.* FROM StaffettaAtletiIscrittiImp")
    'importo Passaggi
    CurrentDb.Execute ("INSERT INTO Passaggi SELECT PassaggiImp.* FROM PassaggiImp")

    PTImportaArchivio CStr(Me!NomeFile)
    CurrentDb.Execute ("Delete * from ScartiIM")
    DoCmd.OpenQuery ("cmdAccodaScartiIM")

    rcsScarti.Open "ScartiIM", CurrentProject.Connection
    If Not rcsScarti.EOF Then
        MsgBox "ATTENZIONE!!!" & vbCrLf & vbCrLf & "Non tutti i dati della minifestazione sono stati caricati corettamente. Consultare il report ""ERRORI IMPORTAZIONE MEETING"" per il dettaglio degli scarti.", vbInformation, "Errore importazione"
    Else
        MsgBox "IMPORTAZIONE EFFETTUATA CORRETTAMENTE"
    End If
    Set rcsScarti = Nothing
    On Error GoTo Err_ImportaDati_Click
Exit_ImportaDati_Click:
    DoCmd.SetWarnings True
    Exit Sub
Err_ImportaDati_Click:
    GestisciErrore "ImportaDati_Click"   ' revisione: messaggio + registro + ripristino avvisi (era: MsgBox Err.Description)
    Call SCollegaTabelleImportaMeeting
    Resume Exit_ImportaDati_Click
End Sub

Private Sub VerificasOCIETà_Click()
    DoCmd.OpenForm "SocietàDaImportareIM", acFormDS
End Sub
