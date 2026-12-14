Attribute VB_Name = "modApplicaMenuLegacyDaTabella"
Option Compare Database
Option Explicit

' ============================================================
' modApplicaMenuLegacyDaTabella
'
' Applica le modifiche pendenti alla CommandBar.
'
' DaGestire=True identifica le voci da elaborare.
'
' L'unico criterio di selezione e' DaGestire=True.

' Crea le voci con StatoVoce=NUOVA in fondo al menu padre.
' Supporta dismissione controllata dei pulsanti, senza eliminare i record.
' Non modifica direttamente Visible o Enabled.
' Non assegna o modifica i Tag.
'
' Tutti gli oggetti DAO sono dichiarati As Object.
' ============================================================

Private Const DB_OPEN_SNAPSHOT As Long = 4
Private Const DB_FAIL_ON_ERROR As Long = 128

Private Const MSO_BUTTON As Long = 1
Private Const MSO_POPUP As Long = 10

' ============================================================
' PROCEDURE PUBBLICHE
' ============================================================

Public Sub VerificaModifichePendentiMenuLegacy()
    Call EseguiConfigurazioneMenuLegacy(True)
End Sub

Public Sub ApplicaConfigurazioneMenuLegacy()

    Call EseguiConfigurazioneMenuLegacy(False)

End Sub

' ============================================================
' VERIFICA E APPLICAZIONE
' ============================================================

Private Sub EseguiConfigurazioneMenuLegacy( _
    ByVal soloVerifica As Boolean)

    On Error GoTo GestioneErrore

    Dim db As Object
    Dim rs As Object
    Dim barra As Object
    Dim ctl As Object

    Dim idVoce As Long
    Dim nomeBarra As String
    Dim esito As String
    Dim tagVoce As String
    Dim stato As String

    Dim tipoPrevisto As Long
    Dim azioneCmd As String
    Dim captionCmd As String
    Dim tooltipCmd As String
    Dim inizioGruppo As Boolean

    Dim esaminati As Long
    Dim aggiornati As Long

    Dim numeroErrore As Long
    Dim descrizioneErrore As String
    Dim idsPendenti As String
    Dim rsPadre As Object
    Dim padre As Object
    Dim statoNuovo As Boolean
    Dim nTrovati As Long
    Dim IdPadre As Long
    Dim idsNuovi As String
    Dim idsDismessi As String

    Set db = CurrentDb

    Set rs = db.OpenRecordset( _
        "SELECT * FROM TabMenuLegacyConfig " & _
        "WHERE DaGestire=True " & _
        "ORDER BY ID", _
        DB_OPEN_SNAPSHOT)

    If rs.EOF Then

        MsgBox "Non risultano modifiche da applicare.", _
               vbInformation

        GoTo Uscita

    End If

    ' ========================================================
    ' PRIMA FASE: VERIFICA PREVENTIVA
    ' ========================================================

    Do Until rs.EOF

        esaminati = esaminati + 1
        idsPendenti = idsPendenti & "," & CStr(CLng(rs!Id))

        idVoce = CLng(rs!Id)

        stato = UCase$(Trim$( _
            CStr(Nz(rs!StatoVoce, ""))))


        nomeBarra = CStr(Nz(rs.Fields("NomeBarra").Value, ""))
        tagVoce = CStr(Nz(rs.Fields("TagNuovo").Value, ""))
        If Len(Trim$(tagVoce)) = 0 Then
            Err.Raise vbObjectError + 8202, , "ID=" & idVoce & ": TagNuovo mancante."
        End If
        If Len(Trim$(nomeBarra)) = 0 Then
            Err.Raise vbObjectError + 8203, , "ID=" & idVoce & ": NomeBarra mancante."
        End If

        Set barra = Application.CommandBars(nomeBarra)
        esito = ""
        Set ctl = Nothing

        statoNuovo = (stato = "NUOVA")
        tipoPrevisto = CLng(Nz(rs.Fields("TipoControlloCodice").Value, 0))
        If stato = "DISMESSA" Then
            If tipoPrevisto <> MSO_BUTTON Then
                Err.Raise vbObjectError + 8240, , _
                    "ID=" & idVoce & ": dismissione consentita solo per pulsanti."
            End If
            Set ctl = RisolviControlloMenuConfig(barra, rs, esito)
            ' Idempotenza: se il pulsante e' gia' stato eliminato, si puo' terminare.
            If ctl Is Nothing Then
                If esito <> "TAG_NUOVO_NON_TROVATO" Then
                    Err.Raise vbObjectError + 8241, , _
                        "ID=" & idVoce & ": Tag non risolvibile: " & esito
                End If
            ElseIf CLng(ctl.Type) <> MSO_BUTTON Then
                Err.Raise vbObjectError + 8242, , _
                    "ID=" & idVoce & ": il controllo non e' un pulsante."
            End If
            If DCount("*", "TabMenuLegacyConfig", _
                "IDPadre=" & idVoce & _
                " AND (StatoVoce Is Null OR StatoVoce<>'DISMESSA')") > 0 Then
                Err.Raise vbObjectError + 8243, , _
                    "ID=" & idVoce & ": presenti voci figlie."
            End If
            idsDismessi = idsDismessi & "," & idVoce
            rs.MoveNext
            GoTo ProssimaVerifica
        End If
        If statoNuovo Then
            If IsNull(rs.Fields("IDPadre").Value) Then
                Err.Raise vbObjectError + 8221, , _
                    "ID=" & idVoce & ": menu padre obbligatorio."
            End If
            IdPadre = CLng(rs.Fields("IDPadre").Value)
            Set rsPadre = db.OpenRecordset( _
                "SELECT * FROM TabMenuLegacyConfig WHERE ID=" & IdPadre, DB_OPEN_SNAPSHOT)
            If rsPadre.EOF Then
                Err.Raise vbObjectError + 8222, , _
                    "ID=" & idVoce & ": menu padre assente."
            End If
            ' I popup storici con StatoVoce Null o vuoto sono attivi.
            If CLng(Nz(rsPadre.Fields("TipoControlloCodice").Value, 0)) <> MSO_POPUP Then
                Err.Raise vbObjectError + 8223, , _
                    "ID=" & idVoce & ": menu padre non e' un popup."
            End If
            Select Case UCase$(Trim$(CStr(Nz(rsPadre.Fields("StatoVoce").Value, ""))))
                Case "DISMESSA", "NUOVA"
                    Err.Raise vbObjectError + 8226, , _
                        "ID=" & idVoce & ": menu padre non utilizzabile."
            End Select
            Set padre = RisolviControlloMenuConfig(barra, rsPadre, esito)
            If padre Is Nothing Then
                Err.Raise vbObjectError + 8224, , _
                    "ID=" & idVoce & ": menu padre non trovato: " & esito
            End If
            rsPadre.Close
            Set rsPadre = Nothing
            Set padre = Nothing
            ' Un Tag giÃ  presente puÃ² essere una creazione parziale da riprendere.
            Set ctl = RisolviControlloMenuConfig(barra, rs, esito)
            If ctl Is Nothing And esito <> "TAG_NUOVO_NON_TROVATO" Then
                Err.Raise vbObjectError + 8225, , _
                    "ID=" & idVoce & ": Tag ambiguo o errato: " & esito
            End If
            idsNuovi = idsNuovi & "," & CStr(idVoce)
        Else
            Set ctl = RisolviControlloMenuConfig(barra, rs, esito)
            If ctl Is Nothing Then
                Err.Raise vbObjectError + 8204, , _
                    "ID=" & idVoce & ": controllo non trovato. " & esito
            End If
        End If

        If Not ctl Is Nothing Then
            If CLng(ctl.Type) <> tipoPrevisto Then
                Err.Raise vbObjectError + 8206, , _
                    "ID=" & idVoce & ": tipo del controllo non coerente."
            End If
        End If

        ' Riprende la verifica comune a comandi e popup.
        If tipoPrevisto <> MSO_BUTTON And tipoPrevisto <> MSO_POPUP Then
            Err.Raise vbObjectError + 8205, , _
                "ID=" & idVoce & ": tipo di controllo non supportato."
        End If
        captionCmd = CStr(Nz(rs.Fields("Caption").Value, ""))
        If Len(Trim$(captionCmd)) = 0 Then
            Err.Raise vbObjectError + 8207, , "ID=" & idVoce & ": Caption vuota."
        End If
        If tipoPrevisto = MSO_BUTTON Then
            azioneCmd = CStr(Nz(rs.Fields("OnAction").Value, ""))
            If InStr(1, azioneCmd, "#NOME?", vbTextCompare) > 0 Then
                Err.Raise vbObjectError + 8208, , "ID=" & idVoce & ": OnAction non valido."
            End If
        End If

        rs.MoveNext
ProssimaVerifica:
    Loop

    ' ========================================================
    ' SOLO VERIFICA: NESSUNA MODIFICA
    ' ========================================================

    If soloVerifica Then

        ' Verifica l'ordine se tutti i controlli pendenti esistono gia'.
        If Len(idsNuovi) = 0 And Len(idsDismessi) = 0 Then _
            Call RiordinaMenuPendenti(True)

        MsgBox "Verifica completata con esito positivo." & _
               vbCrLf & _
               "Voci pendenti: " & esaminati & _
               vbCrLf & _
               "Nessuna modifica applicata.", _
               vbInformation

        GoTo Uscita

    End If

    ' ========================================================
    ' SECONDA FASE: APPLICAZIONE
    ' ========================================================

    rs.MoveFirst

    Do Until rs.EOF

        idVoce = CLng(rs!Id)

        nomeBarra = CStr(Nz(rs.Fields("NomeBarra").Value, ""))

        Set barra = Application.CommandBars(nomeBarra)

        esito = ""
        Set ctl = Nothing

        Set ctl = RisolviControlloMenuConfig(barra, rs, esito)

        If UCase$(Trim$(CStr(Nz(rs!StatoVoce, "")))) = "DISMESSA" Then
            ' Elimina soltanto il controllo; il record storico resta in tabella.
            ' Se gia' assente, la precedente eliminazione viene riconosciuta.
            If Not ctl Is Nothing Then ctl.Delete
            aggiornati = aggiornati + 1
            rs.MoveNext
            GoTo ProssimaApplicazione
        End If

        If ctl Is Nothing Then
            If UCase$(Trim$(Nz(rs.Fields("StatoVoce").Value, ""))) <> "NUOVA" _
                Or esito <> "TAG_NUOVO_NON_TROVATO" Then
                Err.Raise vbObjectError + 8210, , _
                    "ID=" & idVoce & ": controllo non disponibile: " & esito
            End If

            IdPadre = CLng(rs.Fields("IDPadre").Value)
            Set rsPadre = db.OpenRecordset( _
                "SELECT * FROM TabMenuLegacyConfig WHERE ID=" & IdPadre, DB_OPEN_SNAPSHOT)
            Set padre = RisolviControlloMenuConfig(barra, rsPadre, esito)
            If padre Is Nothing Then
                Err.Raise vbObjectError + 8230, , _
                    "ID=" & idVoce & ": padre non disponibile: " & esito
            End If
            ' Senza Position la nuova voce viene inserita in fondo.
            Set ctl = padre.Controls.Add( _
                CLng(rs.Fields("TipoControlloCodice").Value), , , , False)
            ctl.tag = CStr(rs.Fields("TagNuovo").Value)
            Set padre = Nothing
            rsPadre.Close
            Set rsPadre = Nothing
        End If

        tipoPrevisto = CLng( _
            Nz(rs!TipoControlloCodice, 0))

        captionCmd = CStr(Nz(rs!Caption, ""))
        tooltipCmd = CStr(Nz(rs!TooltipText, ""))

        inizioGruppo = CBool( _
            Nz(rs!beginGroup, False))

        ' Descrizione visibile del controllo.
        If StrComp(CStr(ctl.Caption), _
            captionCmd, vbBinaryCompare) <> 0 Then

            ctl.Caption = captionCmd

        End If

        ' Testo descrittivo.
        If StrComp(CStr(ctl.TooltipText), _
            tooltipCmd, vbBinaryCompare) <> 0 Then

            ctl.TooltipText = tooltipCmd

        End If

        ' Separatore precedente al controllo.
        If CBool(ctl.beginGroup) <> _
            inizioGruppo Then

            ctl.beginGroup = inizioGruppo

        End If

        ' OnAction e' applicabile solo ai pulsanti.
        If tipoPrevisto = MSO_BUTTON Then

            azioneCmd = CStr( _
                Nz(rs!onAction, ""))

            ' Mantiene il comportamento precedente:
            ' una stringa vuota non cancella OnAction.
            If Len(Trim$(azioneCmd)) > 0 Then

                If StrComp(CStr(ctl.onAction), _
                    azioneCmd, vbBinaryCompare) <> 0 Then

                    ctl.onAction = azioneCmd

                End If

            End If

        End If

        aggiornati = aggiornati + 1

        rs.MoveNext
ProssimaApplicazione:
    Loop

    ' ========================================================
    ' TERZA FASE: CONDIZIONI DINAMICHE
    ' ========================================================

    ' Il modulo centralizzato rimane l'unico responsabile
    ' della visibilita' effettiva.
    '
    ' Nessuna assegnazione diretta a ctl.Visible
    ' oppure ctl.Enabled.

    ' I nuovi controlli sono ormai creati e identificabili dal Tag.
    ' Il gestore dinamico considera soltanto le voci attive.
    If Len(idsNuovi) > 0 Then
        db.Execute "UPDATE TabMenuLegacyConfig SET StatoVoce='ATTIVA' " & _
            "WHERE StatoVoce='NUOVA' AND ID IN (" & Mid$(idsNuovi, 2) & ")", DB_FAIL_ON_ERROR
    End If

    ' Allinea l'ordine fisico prima del reset dei flag.
    Call RiordinaMenuPendenti(False)

    Call AggiornaVisibilitaMenuApplicativo

    ' ========================================================
    ' QUARTA FASE: CONFERMA APPLICAZIONE
    ' ========================================================

    ' I flag vengono azzerati soltanto dopo che tutte
    ' le operazioni precedenti sono terminate senza
    ' errori propagati al chiamante.

    ' Conferma soltanto le voci elaborate e preventivamente verificate.
    ' Nessun altro processo deve modificare DaGestire durante questa operazione.
    ' Aggiorna solo gli ID presenti nello snapshot verificato.
    ' Non cancella segnalazioni aggiunte successivamente.
    db.Execute _
        "UPDATE TabMenuLegacyConfig " & _
        "SET DaGestire=False " & _
        "WHERE DaGestire=True AND ID IN (" & Mid$(idsPendenti, 2) & ")", _
        DB_FAIL_ON_ERROR

    MsgBox "Configurazione applicata." & _
           vbCrLf & _
           "Voci esaminate: " & esaminati & _
           vbCrLf & _
           "Proprieta' aggiornate: " & aggiornati & _
           vbCrLf & _
           "Flag DaGestire azzerati.", _
           vbInformation

Uscita:

    On Error Resume Next

    If Not rsPadre Is Nothing Then rsPadre.Close
    If Not rs Is Nothing Then rs.Close

    Set rs = Nothing
    Set ctl = Nothing
    Set barra = Nothing
    Set db = Nothing

    Exit Sub

GestioneErrore:

    numeroErrore = Err.Number
    descrizioneErrore = Err.Description

    On Error Resume Next

    If Not rsPadre Is Nothing Then rsPadre.Close
    If Not rs Is Nothing Then rs.Close

    Set rs = Nothing
    Set ctl = Nothing
    Set barra = Nothing
    Set db = Nothing

    On Error GoTo 0

    MsgBox "Operazione interrotta." & vbCrLf & _
           numeroErrore & " - " & descrizioneErrore & _
           vbCrLf & _
           "I flag DaGestire non sono stati azzerati." & _
           vbCrLf & _
           "Verificare eventuali modifiche gia' applicate.", _
           vbExclamation

End Sub
