Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database   'Utilizza il tipo di ordinamento del database per i confronti fra stringhe
Option Explicit
Dim RecMondiale As Single
Dim RecEu As Single
Dim RecIt As Single
Dim CategoriaTemp As Integer
Dim mFiltroBatteria As Boolean
' rev. 27/12/2026: True se il salvataggio in corso cambia davvero la staffetta
' (calcolato in Form_BeforeUpdate, usato in Form_AfterUpdate).
Private mStaffettaModificata As Boolean
' rev. 02/01/2027: True se la casella Sq. del primo atleta e' stata spuntata dal
' programma (proposta per la falsa partenza) e quindi si puo' togliere da sola.
Private mPrimoAutomatico As Boolean

Sub LeggiRecordFin()
    On Error Resume Next
    Dim FineAnnoN As Integer
    Dim FineStagione As Integer

    If Età1 > 24 And Età2 > 24 And Età3 > 24 And Età4 > 24 Then
        CategoriaTemp = Me.CategoriaStaffetta
        RecMondiale = Nz(DLookup("TempoRecord", "TempiRecordMondialiStaffette", "Gara = '" & Me.IdGara & "' And Sesso = '" & Me.Sesso & "'" & " And IdCategoria = " & CategoriaTemp & " And IdVasca =" & Me.IdVasca), 0)
        If IsNull(RecMondiale) Or RecMondiale = 0 Then RecMondiale = 10000
        RecEu = Nz(DLookup("TempoRecord", "TempiRecordEuropeiStaffette", "Gara = '" & Me.IdGara & "' And Sesso = '" & Me.Sesso & "'" & " And IdCategoria = " & CategoriaTemp & " And IdVasca =" & Me.IdVasca), 0)
        If IsNull(RecEu) Or RecEu = 0 Then RecEu = 10000
        RecIt = Nz(DLookup("TempoRecord", "TempiRecordItalianiStaffette", "Gara = '" & Me.IdGara & "' And Sesso = '" & Me.Sesso & "'" & " And IdCategoria = " & CategoriaTemp & " And IdVasca =" & Me.IdVasca), 0)
        If IsNull(RecIt) Or RecIt = 0 Then RecIt = 10000
        On Error GoTo 0
        If CategoriaTemp > 99 And Me.TempoStaffetta > 0 Then
            If Me.TempoStaffetta <= RecMondiale Then
                Me!Primato = 3
                Me!PrimatoCat = CategoriaTemp
                Me!PrimatoPrec = RecMondiale
                Me.DescPrimatoTxt.Visible = True
            ElseIf Me.TempoStaffetta <= RecEu Then
                'If Me!Europea Then
                    Me!Primato = 2
                    Me!PrimatoCat = CategoriaTemp
                    Me!PrimatoPrec = RecEu
                    Me.DescPrimatoTxt.Visible = True
                'Else
                    'Me.DescPrimatoTxt.Visible = False
                    'Me!Primato = 0
                    'Me!PrimatoCat = 0
                    'Me!PrimatoPrec = ""
                'End If
            ElseIf Me.TempoStaffetta <= RecIt Then
                If Me!Nazione = "ITA" Then
                    Me!Primato = 1
                    Me!PrimatoCat = CategoriaTemp
                    Me!PrimatoPrec = RecIt
                    Me.DescPrimatoTxt.Visible = True
                'ElseIf TLim >= TempoGara Then
                    'Me!Primato = 20
                    'Me.DescPrimatoTxt.Visible = True
                Else
                    Me.DescPrimatoTxt.Visible = False
                    Me!Primato = 0
                    Me!PrimatoCat = 0
                    Me!PrimatoPrec = ""
                End If
            Else
                Me.DescPrimatoTxt.Visible = False
                Me!Primato = 0
                Me!PrimatoCat = 0
                Me!PrimatoPrec = ""
            End If
        Else
            Me!Primato = 0
            Me!PrimatoCat = 0
            Me!PrimatoPrec = ""
            Me.DescPrimatoTxt.Visible = False
        End If
    Else
        Me!Primato = 0
        Me!PrimatoCat = 0
        Me!PrimatoPrec = ""
        Me.DescPrimatoTxt.Visible = False
    End If
    RunCommand acCmdSaveRecord
End Sub

Private Sub AnnullaFiltri_Click()
    Me.RecordSource = "MeetingStaffette"
    Me.Filter = "Turno = " & Forms!ImpostaLocalitàMeeting!Turno
    Me.FilterOn = True
    If ImpostaGara <> "0" Then
        Me.Filter = "IdGaraLocalità = " & ImpostaGara & " and Turno = " & Forms!ImpostaLocalitàMeeting!Turno
    Else
        Me.Filter = "Turno = " & Forms!ImpostaLocalitàMeeting!Turno
    End If
    CurrentDb.Execute "delete * from Staffette_Duplicate"
End Sub

Private Sub CategoriaStaffetta_Enter()
    If Età1 > 0 And Età2 > 0 And Età3 > 0 And Età4 > 0 Then
        Call AggCatStaffetta
    End If
End Sub

Private Sub CentGTxt_AfterUpdate()
    If Not IsNull(CentGTxt) Then
        If mID$(CentGTxt, 1, 1) = "0" Then
            CentG = CInt(CentGTxt)
        Else
            If Len(CentGTxt) > 1 Then
                CentG = CInt(CentGTxt)
            Else
                CentG = CInt(CentGTxt) * 10
                CentGTxt = CentG
            End If
        End If
    Else
        CentGTxt = 0
        CentG = 0
    End If
End Sub

Private Sub CentGTxt_Exit(Cancel As Integer)
    TempoStaffetta = MinG * 60 + SecG + CentG / 100
    If TempoStaffetta = 0 Then
        If EsitoGara = 1 Then
            EsitoGara = 2
        End If
        ' rev. 02/01/2027: una staffetta squalificata o ritirata conserva i
        ' passaggi, perche' le frazioni nuotate prima possono essere valide.
        If EsitoGara <> 3 Then
            Passaggio1 = 0
            Passaggio2 = 0
            Passaggio3 = 0
        End If
        Me.Punteggio = 0
        Me.Piazzamento = 99
        Me!Primato = 0
        Me!PrimatoCat = 0
        Me!PrimatoPrec = ""
        Me.DescPrimatoTxt.Visible = False
    Else
        ' rev. 02/01/2027 (come DBMeeting): il tempo di una staffetta squalificata
        ' resta ma non la rende valida. Prima bastava passare da questa casella e
        ' la squalifica si perdeva.
        StaffettaConTempo Me, mPrimoAutomatico
        If EsitoGara = 3 Then Exit Sub             ' niente punti ne' primati
        If Forms!inizio!Comitato = "FIN" And Me.Valida Then
            Call LeggiRecordFin ' personalizzazione fin
        End If
        If Me.Valida Then
            Dim db As Object
            Dim QdfPunteggio As Object
            Dim RcsPunteggio As Object
            Set db = CurrentDb()
            Set QdfPunteggio = db.QueryDefs("QryPunteggioTabellareStaffette")
            QdfPunteggio.Parameters("CategoriaImp") = Me.CategoriaStaffetta
            QdfPunteggio.Parameters("SessoImp") = Sesso
            QdfPunteggio.Parameters("GaraImp") = IdGara
            QdfPunteggio.Parameters("VascaImp") = Me!IdVasca
            Set RcsPunteggio = QdfPunteggio.OpenRecordset()
            If Not RcsPunteggio.EOF Then
                If RcsPunteggio!TempoBase <> 0 Then
                    Me!PuntiTab = Format((RcsPunteggio!TempoBase / Me.TempoStaffetta) * 1000, "###0.00")
                Else
                    Me!PuntiTab = Format(1000, "###0.00")
                End If
                If Me!TipoPunteggio = 1 Then
                    Me!Punteggio = Me!PuntiTab
                End If
            End If
        End If
    End If
End Sub

Private Sub CentP1_Enter()
    If MinP1 + SecP1 = 0 Then
        MinP2 = 0
        MinP3 = 0
        SecP2 = 0
        SecP3 = 0
        CentP1 = 0
        CentP2 = 0
        CentP3 = 0
        Passaggio1 = 0
        Passaggio2 = 0
        Passaggio3 = 0
        'If Me.CodiceAtleta1 = CodiceFittizio Then
            'Me.CodiceAtleta1.SetFocus
        'Else
            CercaRegistrazione.SetFocus
        'End If
    End If
End Sub

Private Sub CentP1_Exit(Cancel As Integer)
    If MinP1 + SecP1 > 0 Then
        Passaggio1 = (MinP1 * 60) + SecP1 + (CentP1 / 100)
    End If
End Sub

Private Sub CentP2_Enter()
    If MinP2 + SecP2 = 0 Then
        CentP2 = 0
        Passaggio2 = 0
        CercaRegistrazione.SetFocus
    End If
End Sub

Private Sub CentP2_Exit(Cancel As Integer)
    If MinP2 + SecP2 > 0 Then
        Passaggio2 = (MinP2 * 60) + SecP2 + (CentP2 / 100)
    End If
End Sub

Private Sub CentP3_Enter()
    If MinP3 + SecP3 = 0 Then
        CentP3 = 0
        Passaggio3 = 0
        CercaRegistrazione.SetFocus
    End If
End Sub

Private Sub CentP3_Exit(Cancel As Integer)
    If MinP3 + SecP3 > 0 Then
        Passaggio3 = (MinP3 * 60) + SecP3 + (CentP3 / 100)
        CercaRegistrazione.SetFocus
    End If
End Sub

Private Sub CercaBatteria_AfterUpdate()
    Me.FilterOn = False
    mFiltroBatteria = True
    Me.Filter = "Turno = " & Forms!ImpostaLocalitàMeeting!Turno & " and seriecrono = " & CercaBatteria
    Me.FilterOn = True
    CercaBatteria = ""
    Me.ImpostaGara = 0
    'If Not Me.RecordsetClone.RecordCount > 0 Then
        'mFiltroBatteria = False
        'Me.Filter = "Turno = " & Forms!ImpostaLocalitàMeeting!Turno
        'Me.FilterOn = True
        'MsgBox "SERIE CRONOMETRICA NON TROVATA NEL TURNO IMPOSTATO", vbExclamation, "SERIE O BATTERIA NON TROVATA"
    'End If
End Sub

Private Sub CercaRegistrazione_AfterUpdate()
    Dim CercaRegistrazioneTemp As Integer
    Dim Messaggio As String
    If CercaSocietà <> "" Then
        CercaSocietà = ""
        ImpostaGara = 0
        CercaRegistrazioneTemp = CercaRegistrazione
        Me.Filter = "Turno = " & Forms!ImpostaLocalitàMeeting!Turno
        CercaRegistrazione = CercaRegistrazioneTemp
    End If
    Me.RecordsetClone.FindFirst "[Registrazione] = " & Me![CercaRegistrazione]
    If Me.RecordsetClone.NoMatch Then
        Messaggio = "Codice di registrazione errato o non presente nella gara selezionata (controllare l'impostazione gara)"
        Beep
        MsgBox Messaggio
        CercaRegistrazione = Me.Registrazione
    Else
        Me.Bookmark = RecordsetClone.Bookmark
    End If
    MinG.SetFocus
End Sub
Private Sub CercaSocietà_AfterUpdate()
    Me.SelezionaAssenti = ""
    If Not Me.RecordSource = "MeetingStaffette" Then
        Me.RecordSource = "MeetingStaffette"
    End If
    Me.Filter = "Società like '*" & CercaSocietà & "*' and Turno = " & Forms!ImpostaLocalitàMeeting!Turno
    CercaSocietà.Requery
    ImpostaGara = 0
    Me.FilterOn = True
End Sub

Private Sub CodiceAtleta1_AfterUpdate()
    If Età1 > 0 And Età2 > 0 And Età3 > 0 And Età4 > 0 Then
        'Call AggCatStaffetta
        Me.CategoriaStaffetta = CatStaffettaIscrizioni(Me.AnnoNascita1, Me.AnnoNascita2, Me.AnnoNascita3, Me.AnnoNascita4, Me!Sesso1, Me!Sesso2, Me!Sesso3, Me!Sesso4, Me!TipoAtleta1)
    End If
End Sub

Private Sub CodiceAtleta1_Enter()
    Me.CodiceAtleta1.Requery
End Sub

Private Sub CodiceAtleta2_AfterUpdate()
    If Età1 > 0 And Età2 > 0 And Età3 > 0 And Età4 > 0 Then
        'Call AggCatStaffetta
        Me.CategoriaStaffetta = CatStaffettaIscrizioni(Me.AnnoNascita1, Me.AnnoNascita2, Me.AnnoNascita3, Me.AnnoNascita4, Me!Sesso1, Me!Sesso2, Me!Sesso3, Me!Sesso4, Me!TipoAtleta1)
    End If
End Sub

Private Sub CodiceAtleta2_Enter()
    Me.CodiceAtleta2.Requery
    If CodiceAtleta1 = DLookup("CodiceFittizio", "DimCodici") Then
        Me.DescStaffettone.SetFocus
    End If
End Sub

Private Sub CodiceAtleta3_AfterUpdate()
    If Età1 > 0 And Età2 > 0 And Età3 > 0 And Età4 > 0 Then
        'Call AggCatStaffetta
        Me.CategoriaStaffetta = CatStaffettaIscrizioni(Me.AnnoNascita1, Me.AnnoNascita2, Me.AnnoNascita3, Me.AnnoNascita4, Me!Sesso1, Me!Sesso2, Me!Sesso3, Me!Sesso4, Me!TipoAtleta1)
    End If
End Sub

Private Sub CodiceAtleta3_Enter()
    Me.CodiceAtleta3.Requery
End Sub

Private Sub CodiceAtleta4_AfterUpdate()
    If Età1 > 0 And Età2 > 0 And Età3 > 0 And Età4 > 0 Then
        'Call AggCatStaffetta
        Me.CategoriaStaffetta = CatStaffettaIscrizioni(Me.AnnoNascita1, Me.AnnoNascita2, Me.AnnoNascita3, Me.AnnoNascita4, Me!Sesso1, Me!Sesso2, Me!Sesso3, Me!Sesso4, Me!TipoAtleta1)
    End If
End Sub

Private Sub CodiceAtleta4_Enter()
    Me.CodiceAtleta4.Requery
End Sub

Private Sub CodSocietà_AfterUpdate()
    CodiceAtleta1.Requery
    CodiceAtleta2.Requery
    CodiceAtleta3.Requery
    CodiceAtleta4.Requery
End Sub

Private Sub CodSocietà_NotInList(NewData As String, Response As Integer)
    DoCmd.CancelEvent
    Response = acDataErrContinue
    DoCmd.OpenForm "SceltaSocietà", acPreview, , "Società Like '*" & NewData & "*'", , acDialog, Me.Name & ";" & "CodSocietà"
On Error GoTo err_CodSocietà_NotInList
    Me.CodSocietà = Forms!SceltaSocietà!CodSocietà
    DoCmd.Close acForm, "sceltaSocietà"
exit_CodSocietà_NotInList:
    Exit Sub
err_CodSocietà_NotInList:
    MsgBox "Nessuna società corrispondente all'inserimento", vbInformation
    Me.CodSocietà = ""
    DoCmd.Close acForm, "sceltaSocietà"
    Resume exit_CodSocietà_NotInList
End Sub

Private Sub DescStaffettone_Exit(Cancel As Integer)
    Me.CategoriaStaffetta.SetFocus
End Sub

Private Sub Esci_Click()
On Error GoTo Err_Esci_Click
    DoCmd.Close
Exit_Esci_Click:
    Exit Sub
Err_Esci_Click:
    GestisciErrore "Esci_Click"   ' revisione: messaggio + registro + ripristino avvisi (era: MsgBox Error$)
    Resume Exit_Esci_Click
End Sub
Private Sub EsitoGara_AfterUpdate()
    If EsitoGara <> 1 Then
        Me.DescPrimatoTxt.Visible = False
        Punteggio = 0
        Me.PuntiTab = Punteggio
        Me!Piazzamento = 99
        Me!Primato = 0
        Me!PrimatoCat = 0
        Me!PrimatoPrec = ""
        ' il ritirato (squalifica 9) perde il tempo come l'assente, ma i passaggi restano
        If EsitoGara <> 3 Or Nz(Me.Squalifica, 0) = SQ_RITIRATO Then
            TempoStaffetta = 0
            MinG = 0
            SecG = 0
            CentG = 0
            CentGTxt = 0
            If EsitoGara = 2 Then                  ' assente (era 4, il vecchio ritirato)
                MinP1 = 0
                MinP2 = 0
                MinP3 = 0
                SecP1 = 0
                SecP2 = 0
                SecP3 = 0
                CentP1 = 0
                CentP2 = 0
                CentP3 = 0
                Passaggio1 = 0
                Passaggio2 = 0
                Passaggio3 = 0
            End If
        End If
    End If
    If EsitoGara = 3 Then
        If Nz(Me.Squalifica, 0) = 0 Then Me.Squalifica = SQ_FALSA_PARTENZA   ' proposta
        AllineaStaffettisti Me, mPrimoAutomatico
        Me.Squalifica.SetFocus
    Else
        Me.Squalifica = 0
        AllineaStaffettisti Me, mPrimoAutomatico
    End If
End Sub

' ---- Squalifica (rev. 02/01/2027, tracciato FIN Rev. 6) ----
' Il ritirato e' un tipo di squalifica. Le caselle Sq. accanto ai nomi decidono
' lo Status delle singole frazioni nel file FIN: il primo atleta resta valido se
' l'infrazione e' di un altro. Le regole sono in modTracciatoFin.
Private Sub Squalifica_AfterUpdate()
    If Not SqualificaStaffettaScelta(Me) Then Exit Sub
    Me!EsitoGara = 3
    EsitoGara_AfterUpdate
End Sub

Private Sub SqualificaAtleta1_AfterUpdate()
    StaffettistaScelto Me, 1, mPrimoAutomatico
End Sub

Private Sub SqualificaAtleta2_AfterUpdate()
    StaffettistaScelto Me, 2, mPrimoAutomatico
End Sub

Private Sub SqualificaAtleta3_AfterUpdate()
    StaffettistaScelto Me, 3, mPrimoAutomatico
End Sub

Private Sub SqualificaAtleta4_AfterUpdate()
    StaffettistaScelto Me, 4, mPrimoAutomatico
End Sub

Private Sub FiltraDuplicati_Click()
    DoCmd.SetWarnings False
    If Me.RecordSource = "MeetingStaffette" Then
        EseguiQuery "cmdCreaStaffette_Duplicate"
    End If
    If DCount("CodSocietà", "Staffette_Duplicate") > 0 Then
        Me.RecordSource = "MeetingStaffette_Duplicati"
        If ImpostaGara <> "0" Then
            Me.Filter = "IdGaraLocalità = " & ImpostaGara
            Me.FilterOn = True
        Else
            Me.Filter = "Turno = " & Forms!ImpostaLocalitàMeeting!Turno
            Me.FilterOn = True
        End If
    Else
        MsgBox "NON RISULTANO STEFFETTE DUPLICATE", vbInformation + vbOKOnly, "NESSUN DUPLICATO"
        Me.CercaRegistrazione.SetFocus
    End If
End Sub

Private Sub Form_Activate()
    ImpostaGara.Requery
    VisualizzaLocalità = Forms!ImpostaLocalitàMeeting!CercaLocalità.Column(1) & " - T" & Forms!ImpostaLocalitàMeeting!Turno
    CercaRegistrazione.SetFocus
    CodiceAtleta1.Requery
    CodiceAtleta2.Requery
    CodiceAtleta3.Requery
    CodiceAtleta4.Requery
End Sub

Private Sub Form_AfterUpdate()

    DoCmd.SetWarnings False
    EseguiQuery "cmdAggTempoUltimoPassaggio_Parziale_Staffetta"
    ' rev. 27/12/2026 (come DBMeeting e come la maschera individuale): se il
    ' risultato e' cambiato la gara torna "non stampata", cosi' Premiazioni la
    ' rielabora prima di mostrare i premiati.
    If mStaffettaModificata Then
        Dim db As Object, qdf As Object
        Set db = CurrentDb
        Set qdf = db.QueryDefs("QCmdResetRistampa")
        qdf.Parameters("GaraImp") = Me!IdGaraLocalità
        qdf.Execute
        qdf.Close
    End If
    mStaffettaModificata = False
    DoCmd.SetWarnings True
End Sub

' True se almeno un controllo collegato ai dati ha un valore diverso da quello
' salvato. Serve perche' Form_Current riassegna categoria e primati a ogni
' staffetta visualizzata: Access la salva anche se non e' cambiato nulla, e
' senza questo controllo basterebbe scorrere le staffette per far risultare
' la gara non stampata. Si puo' chiamare solo da Form_BeforeUpdate (OldValue).
Private Function StaffettaModificata() As Boolean
    Dim ctl As Object, origine As String
    If Me.NewRecord Then
        StaffettaModificata = True
        Exit Function
    End If
    On Error Resume Next                 ' etichette e pulsanti non hanno ControlSource
    For Each ctl In Me.Controls
        origine = ""
        origine = ctl.ControlSource
        If Len(origine) > 0 And Left$(origine, 1) <> "=" Then
            ' confronto come testo: Null e "" sono uguali, "119" e 119 anche
            If CStr(Nz(ctl.Value, "")) <> CStr(Nz(ctl.OldValue, "")) Then
                StaffettaModificata = True
                Exit Function
            End If
        End If
    Next ctl
End Function

' rev. 27/12/2026: prepara la barra dei pulsanti (casella Risultati web).
Private Sub Form_Open(Cancel As Integer)
    PreparaBarraStampa Me        ' modAzioniRisultati
End Sub

Private Sub Form_BeforeUpdate(Cancel As Integer)
    Dim Messaggio As String
    Dim sqlTxt As String
    Dim RcsConteggioStaffette As Object
    Dim risposta As Integer

    mStaffettaModificata = StaffettaModificata()   ' rev. 27/12/2026, vedi Form_AfterUpdate
    AvvisaStaffettistaMancante Me                  ' rev. 02/01/2027
    If Valida Then
        If Me.CodSocietà = "" Or IsNull(Me.CodSocietà) Then
            Cancel = True
            Me.Undo
            Exit Sub
        End If

        sqlTxt = "SELECT Count(Staffette.IdGaraLocalità) AS Conteggio"
        sqlTxt = sqlTxt & " FROM GareLocalità INNER JOIN Staffette ON GareLocalità.IdgaraLocalità = Staffette.IdGaraLocalità"
        sqlTxt = sqlTxt & " WHERE Staffette.CodSocietà = '" & Me.CodSocietà & "' AND GareLocalità.IdgaraLocalità = " & Me.IdGaraLocalità & " and Staffette.CategoriaStaffetta = """ & Me.CategoriaStaffetta & """ AND Staffette.Valida = True"
        'Set QdfConteggioStaffette = Db.CreateQueryDef("", SqlTxt)
        'Set RcsConteggioStaffette = QdfConteggioStaffette.OpenRecordset()
        Set RcsConteggioStaffette = CurrentDb.OpenRecordset(sqlTxt)

        If IsNull(CodSocietà) Or IsNull(IdGaraLocalità) Or IdGaraLocalità = 0 Then
            Me.Undo
            Exit Sub
        End If
        If CategoriaStaffetta = 0 Then
            DoCmd.CancelEvent
            Beep
            Messaggio = "Compilare il campo Categoria, oppure premere 'ESC' per annullare i dati inseriti."
            MsgBox Messaggio, vbOKOnly, "Categoria non compilato"
            CategoriaStaffetta.SetFocus
            Exit Sub
        End If

        If Me.NewRecord Then
            If RcsConteggioStaffette!Conteggio > 0 Then
                Beep
                risposta = MsgBox("Attenzione!!!" & vbCrLf & "La Società risulta già iscritta con altra staffetta di pari categoria e sesso." & vbCrLf & "Inserire questa staffetta fuori gara?", vbExclamation + vbYesNoCancel + vbDefaultButton3, "Staffetta duplicata")
                If risposta = vbYes Then
                    Me!Valida = False
                ElseIf risposta = vbCancel Then
                    Cancel = True
                    Exit Sub
                End If
            End If
            Me.ProgressivoStaffette = Me!ProgressivoStaffette + 1
            Me!Registrazione = Me!ProgressivoStaffette
        'Else
            'If RcsConteggioStaffette!Conteggio > 1 And Me.Valida Then
                'Beep
                'risposta = MsgBox("Attenzione!!!" & vbCrLf & "La Società risulta già iscritta con altra staffetta di pari categoria e sesso." & vbCrLf & "Inserire questa staffetta fuori gara?", vbExclamation + vbYesNoCancel + vbDefaultButton3, "Staffetta duplicata")
                'If risposta = vbYes Then
                    'Me!Valida = False
                'ElseIf risposta = vbCancel Then
                    'Cancel = True
                    'Exit Sub
                'End If
            'End If
        End If
    End If
End Sub

Private Sub Form_Close()
    DoCmd.SetWarnings False
    If Not IsNull(Me.OpenArgs) Then
        DoCmd.OpenForm (Me.OpenArgs)
    Else
        DoCmd.OpenForm "Inizio"
    End If
    DoCmd.SetWarnings True
End Sub
Private Sub Form_Current()
    If Me.RecordSource = "MeetingStaffette_Duplicati" Then
        Me.FiltroAttivo.Visible = True
    Else
        Me.FiltroAttivo.Visible = False
    End If
    CercaRegistrazione = Me.Registrazione
    CentGTxt = Format(CentG, "00")
    mPrimoAutomatico = SoloPrimoSqualificato(Me)   ' rev. 02/01/2027
    CodiceAtleta1.TabStop = True
    CodiceAtleta2.TabStop = True
    CodiceAtleta3.TabStop = True
    CodiceAtleta4.TabStop = True
    'If Me!Primato > 0 Then
        'Me.DescPrimatoTxt.Visible = True
    'Else
        'Me.DescPrimatoTxt.Visible = False
    'End If
    If Not Me.NewRecord Then
        Call AggCatStaffetta
        If Forms!inizio!Comitato = "FIN" Then
            Call LeggiRecordFin ' personalizzazione fin
        End If
        IdGaraLocalità.Locked = True
        CodSocietà.Locked = True
        CategoriaStaffetta.Locked = True
        CodiceAtleta1.Requery
        CodiceAtleta2.Requery
        CodiceAtleta3.Requery
        CodiceAtleta4.Requery
        IdGaraLocalità.TabStop = False
        CodSocietà.TabStop = False
        CategoriaStaffetta.TabStop = False
        If CodiceAtleta1 <> CodiceFittizio Then
            CodiceAtleta1.TabStop = False
        Else
            CodiceAtleta1.TabStop = True
        End If
        If CodiceAtleta2 <> CodiceFittizio Then
            CodiceAtleta2.TabStop = False
        Else
            CodiceAtleta2.TabStop = True
        End If
        If CodiceAtleta3 <> CodiceFittizio Then
            CodiceAtleta3.TabStop = False
        Else
            CodiceAtleta3.TabStop = True
        End If
        If CodiceAtleta4 <> CodiceFittizio Then
            CodiceAtleta4.TabStop = False
        Else
            CodiceAtleta4.TabStop = True
        End If
        CercaRegistrazione.SetFocus
        MinP1 = MinG1
        SecP1 = SecG1
        CentP1 = CentG1
        If MinG2 + SecG2 > 0 Then
            MinP2 = MinG1 + MinG2 + Int((SecG1 + SecG2) / 60)
            SecP2 = SecG2 + SecG1 - (Int((SecG1 + SecG2) / 60) * 60) + (Int((CentG1 + CentG2) / 100))
            CentP2 = CentG1 + CentG2 - Int((CentG1 + CentG2) / 100) * 100
        Else
            MinP2 = 0
            SecP2 = 0
            CentP2 = 0
        End If
        If MinG3 + SecG3 > 0 Then
            MinP3 = MinP2 + MinG3 + Int((SecP2 + SecG3) / 60)
            SecP3 = SecP2 + SecG3 - (Int((SecP2 + SecG3) / 60) * 60) + (Int((CentP2 + CentG3) / 100))
            CentP3 = CentP2 + CentG3 - (Int((CentP2 + CentG3) / 100) * 100)
        Else
            MinP3 = 0
            SecP3 = 0
            CentP3 = 0
        End If
    Else
        If IsNull(ImpostaGara) Then
            ImpostaGara = DLookup("IdGaraLocalità", "QGarePerLocalità", "Staffetta = -1")
        End If
        If ImpostaGara <> 0 Then
            IdGaraLocalità = ImpostaGara
            Me!Sesso = DLookup("Sesso", "GareLocalità", "IdGaraLocalità = " & ImpostaGara)
        End If
        CodiceAtleta1 = DLookup("Codicefittizio", "DimCodici")
        CodiceAtleta2 = CodiceAtleta1
        CodiceAtleta3 = CodiceAtleta1
        CodiceAtleta4 = CodiceAtleta1
        MinP1 = 0
        MinP2 = 0
        MinP3 = 0
        SecP1 = 0
        SecP2 = 0
        SecP3 = 0
        CentP1 = 0
        CentP2 = 0
        CentP3 = 0
        IdGaraLocalità.Locked = False
        CodSocietà.Locked = False
        CategoriaStaffetta.Locked = False
        CodiceAtleta1.Locked = False
        CodiceAtleta2.Locked = False
        CodiceAtleta3.Locked = False
        CodiceAtleta4.Locked = False
        IdGaraLocalità.TabStop = True
        CodSocietà.TabStop = True
        CategoriaStaffetta.TabStop = True
        CodiceAtleta1.TabStop = True
        CodiceAtleta2.TabStop = True
        CodiceAtleta3.TabStop = True
        CodiceAtleta4.TabStop = True
        CercaRegistrazione = ""
        CodSocietà.SetFocus
    End If
End Sub

Private Sub Form_Deactivate()
    On Error Resume Next
    DoCmd.RunCommand acCmdSaveRecord
End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
    Select Case KeyCode
        Case vbKey1
            If (Shift And acCtrlMask) > 0 Then
                Me.SerieCrono.SetFocus
            End If
        Case vbKey2
            If (Shift And acCtrlMask) > 0 Then
                Me.Corsia.SetFocus
            End If
        Case vbKey3
            If (Shift And acCtrlMask) > 0 Then
                Me.CercaSocietà.SetFocus
            End If
        Case vbKey4
            If (Shift And acCtrlMask) > 0 Then
                Call FiltraDuplicati_Click
            End If
        Case vbKey5
            If (Shift And acCtrlMask) > 0 Then
                Call AnnullaFiltri_Click
            End If
    End Select
End Sub

Private Sub IdGaraLocalità_AfterUpdate()
    Me!Sesso = DLookup("Sesso", "GareLocalità", "IdgaraLocalità = " & IdGaraLocalità)
    'IdLocalità = Forms!ImpostaLocalitàMeeting!CercaLocalità
    If IsNull(CodiceAtleta1) Then
        CodiceAtleta1 = DLookup("Codicefittizio", "DimCodici")
    End If
    If IsNull(CodiceAtleta2) Then
        CodiceAtleta2 = DLookup("Codicefittizio", "DimCodici")
    End If
    If IsNull(CodiceAtleta3) Then
        CodiceAtleta3 = DLookup("Codicefittizio", "DimCodici")
    End If
    If IsNull(CodiceAtleta4) Then
        CodiceAtleta4 = DLookup("Codicefittizio", "DimCodici")
    End If
End Sub

Private Sub IdGaraLocalità_Exit(Cancel As Integer)
    Me.SessoImpostato = Me.IdGaraLocalità.Column(2)
End Sub

Private Sub ImpostaGara_AfterUpdate()
    'SendKeys "{ESC}", True
    Me.FilterOn = False
    CercaSocietà = ""
    Me.RecordSource = "MeetingStaffette"
    If ImpostaGara <> 0 Then
        Me.Filter = "IdGaraLocalità = " & ImpostaGara
        Me.FilterOn = True
    Else
        Me.Filter = "Turno = " & Forms!ImpostaLocalitàMeeting!Turno
        Me.FilterOn = True
    End If
    Me.CercaBatteria = ""
    mFiltroBatteria = False
    CercaRegistrazione.SetFocus
    If Me.NewRecord Then
        IdGaraLocalità = ImpostaGara
        Me!Sesso = DLookup("Sesso", "GareLocalità", "IdgaraLocalità = " & IdGaraLocalità)
        CategoriaStaffetta = DLookup("Categoria", "GareLocalità", "IdgaraLocalità = " & IdGaraLocalità)
        CercaRegistrazione = Me.Registrazione
        CodSocietà.SetFocus
        CodiceAtleta1 = DLookup("Codicefittizio", "DimCodici")
        CodiceAtleta2 = CodiceAtleta1
        CodiceAtleta3 = CodiceAtleta1
        CodiceAtleta4 = CodiceAtleta1
    End If
End Sub

Private Sub ImpostaGara_Enter()
    ImpostaGara.Requery
End Sub

Private Sub MinG_AfterUpdate()
    If IsNull(MinG) Then
        MinG = 0
    End If
End Sub
Private Sub SecG_AfterUpdate()
    If IsNull(SecG) Then
        SecG = 0
    End If
End Sub

Private Sub SelezionaAssenti_AfterUpdate()
    If SelezionaAssenti = "Sì" Then
        Me.CercaSocietà = ""
        Me.Filter = "EsitoGara = 2 and Turno = " & Forms!ImpostaLocalitàMeeting!Turno
    Else
        Me.Filter = "Società like '*" & CercaSocietà & "*' and Turno = " & Forms!ImpostaLocalitàMeeting!Turno
    End If
    ImpostaGara = 0
    Me.FilterOn = True
End Sub

' ---- Barra dei pulsanti nel piede (rev. 27/12/2026, come DBMeeting) ----
' Tutto il lavoro e' in modAzioniRisultati, uguale per le due maschere dei
' risultati: qui si passa solo la maschera. Sostituisce il pulsante Stampa che
' era nel corpo (usava ReportStaffetteRisultati, senza i passaggi).
Private Sub Stampa_Click()
    AzioneStampaStaffetta Me
End Sub

Private Sub StampaPremiazioni_Click()
    AzionePremiazioniStaffetta Me
End Sub

Private Sub BatterieOnline_Click()
    AzioneBatterieOnline Me
End Sub

Private Sub Elimina_Click()
On Error GoTo Err_Elimina_Click
    If Not IsNull(CodSocietà) Then
        Dim risposta As Integer
        Dim idGaraEliminata As Long          ' letta prima: dopo la cancellazione la maschera e' su un'altra riga
        idGaraEliminata = Nz(Me!IdGaraLocalità, 0)
        risposta = MsgBox("Attenzione!!!" & vbCrLf & "Confermi l'eliminazione della staffetta", vbOKCancel + vbDefaultButton2 + vbInformation, "Cancellazione Staffetta")
        If risposta = vbOK Then
            DoCmd.SetWarnings False
            DoCmd.RunCommand acCmdDeleteRecord
            ' rev. 27/12/2026: la classifica cambia, la gara va rielaborata
            CurrentDb.Execute "UPDATE GareLocalità SET Stampato = False WHERE IdGaraLocalità = " & idGaraEliminata
            'DoCmd.DoMenuItem acFormBar, acEditMenu, 8, , acMenuVer70
            'DoCmd.DoMenuItem acFormBar, acEditMenu, 6, , acMenuVer70
            DoCmd.SetWarnings True
            CurrentDb.Execute "delete * from StaffettaAtletiIscritti where codiceAtleta = '" & CodiceAtleta1 & "' and IdgaraLocalità = " & Me!IdGaraLocalità
            CurrentDb.Execute "delete * from StaffettaAtletiIscritti where codiceAtleta = '" & CodiceAtleta2 & "' and IdgaraLocalità = " & Me!IdGaraLocalità
            CurrentDb.Execute "delete * from StaffettaAtletiIscritti where codiceAtleta = '" & CodiceAtleta3 & "' and IdgaraLocalità = " & Me!IdGaraLocalità
            CurrentDb.Execute "delete * from StaffettaAtletiIscritti where codiceAtleta = '" & CodiceAtleta4 & "' and IdgaraLocalità = " & Me!IdGaraLocalità
            On Error Resume Next
            'DoCmd.GoToRecord acActiveDataObject, , acPrevious
            Me.Filter = "Turno = " & Forms!ImpostaLocalitàMeeting!Turno
            CercaSocietà = ""
        End If
    End If
Exit_Elimina_Click:
    Exit Sub

Err_Elimina_Click:
    GestisciErrore "Elimina_Click"   ' revisione: messaggio + registro + ripristino avvisi (era: MsgBox Err.Description)
    Resume Exit_Elimina_Click

End Sub
Private Sub AggCatStaffetta()
    If Me!TipoAtleta1 = "M" Then
        Dim LimiteInf As Integer
        If Età1 > 0 And Età2 > 0 And Età3 > 0 And Età4 > 0 Then
            LimiteInf = Età1 + Età2 + Età3 + Età4
            If Forms!inizio!Comitato = "Uisp" Then
                Select Case LimiteInf
                    Case 68 To 79
                        CategoriaStaffetta = 79
                    Case 80 To 119
                        CategoriaStaffetta = 119
                    Case 120 To 159
                        CategoriaStaffetta = 159
                    Case 160 To 199
                        CategoriaStaffetta = 199
                    Case 200 To 239
                        CategoriaStaffetta = 239
                    Case 240 To 279
                        CategoriaStaffetta = 279
                    Case 280 To 319
                        CategoriaStaffetta = 319
                    Case 320 To 999
                        CategoriaStaffetta = 999
                End Select
            Else
                Select Case LimiteInf
                    Case 80 To 99
                        CategoriaStaffetta = 99
                    Case 100 To 119
                        CategoriaStaffetta = 119
                    Case 120 To 159
                        CategoriaStaffetta = 159
                    Case 160 To 199
                        CategoriaStaffetta = 199
                    Case 200 To 239
                        CategoriaStaffetta = 239
                    Case 240 To 279
                        CategoriaStaffetta = 279
                    Case 280 To 319
                        CategoriaStaffetta = 319
                    Case 320 To 359
                        CategoriaStaffetta = 359
                    Case 360 To 399
                        CategoriaStaffetta = 399
                End Select
            End If
        End If
    End If
End Sub
