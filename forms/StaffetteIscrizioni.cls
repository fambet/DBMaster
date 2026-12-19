Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database   'Utilizza il tipo di ordinamento del database per i confronti fra stringhe
Option Explicit
Sub CategoriaStaffettaAgonisti()
    Dim NomeCampoCategoria(4) As String
    Dim OrdineCategoria As Integer
    Dim OrdineCategoriaTemp As Integer
    Dim i As Integer

    If Categoria1 <> "D" And Categoria2 <> "D" And Categoria3 <> "D" And Categoria4 <> "D" Then
        If (Not CategoriaStaffettaTxt = "A" Or IsNull(CategoriaStaffettaTxt)) And Me.Valida Then
            If IsNumeric(Right(Categoria1, 1)) Then
                NomeCampoCategoria(0) = Left(Categoria1, Len(Categoria1) - 1)
            Else
                NomeCampoCategoria(0) = Categoria1
            End If
            If IsNumeric(Right(Categoria2, 1)) Then
                NomeCampoCategoria(1) = Left(Categoria2, Len(Categoria2) - 1)
            Else
                NomeCampoCategoria(1) = Categoria2
            End If
            If IsNumeric(Right(Categoria3, 1)) Then
                NomeCampoCategoria(2) = Left(Categoria3, Len(Categoria3) - 1)
            Else
                NomeCampoCategoria(2) = Categoria3
            End If
            If IsNumeric(Right(Categoria4, 1)) Then
                NomeCampoCategoria(3) = Left(Categoria4, Len(Categoria4) - 1)
            Else
                NomeCampoCategoria(3) = Categoria4
            End If
            OrdineCategoriaTemp = DLookup("Ordinamento", "DescCategorie", "categoria = '" & NomeCampoCategoria(0) & "'")
            For i = 1 To 3
                OrdineCategoria = DLookup("Ordinamento", "DescCategorie", "categoria = '" & NomeCampoCategoria(i) & "'")
                If OrdineCategoriaTemp < OrdineCategoria Then
                   OrdineCategoriaTemp = OrdineCategoria
                End If
            Next i
            CategoriaStaffettaTxt = DLookup("Categoria", "DescCategorie", "Ordinamento = " & OrdineCategoriaTemp)
        End If
    End If
End Sub
Private Sub AnnullaFiltri_Click()
    Me.RecordSource = "MeetingStaffette"
    Me.Filter = "Turno = " & Forms!ImpostaLocalitàMeeting!Turno
    Me.FilterOn = True
    CurrentDb.Execute "delete * from Staffette_Duplicate"
End Sub

Private Sub Atleta1_AfterUpdate()
    If Me.Atleta1 = "" Then
        Me.Atleta1 = DLookup("Codicefittizio", "DimCodici")
    End If
    'Dim LimiteInf As Integer
    If Not Me.NewRecord And Atleta1 <> DLookup("Codicefittizio", "DimCodici") And Atleta1.OldValue <> Atleta1 Then
        CurrentDb.Execute "delete * from StaffettaAtletiIscritti where codiceAtleta = '" & Atleta1.OldValue & "' and IdgaraLocalità = " & Me!IdGaraLocalità
    End If
    If Atleta1 = DLookup("Codicefittizio", "DimCodici") Then
        Atleta2.Enabled = True
        Atleta3.Enabled = True
        Atleta4.Enabled = True
        'If Not Me.NewRecord Then
            'CurrentDb.Execute "delete * from StaffettaAtletiIscritti where codiceAtleta = '" & Atleta1.OldValue & "' and IdgaraLocalità = " & Me!IdGaraLocalità
        'End If
        Exit Sub
    End If
    'If Atleta1.OldValue <> Atleta1 Or Me.NewRecord Then
        CodiceAtleta1 = Atleta1
        'If Not Me.NewRecord Then
            'CurrentDb.Execute "delete * from StaffettaAtletiIscritti where codiceAtleta = '" & Atleta1.OldValue & "' and IdgaraLocalità = " & Me!IdGaraLocalità
        'End If
        If Atleta1 <> "" And Not IsNull(Atleta1) Then
            Dim ConteggioStaffette As Integer
            Dim risposta As Integer
            If DCount("CodiceAtleta", "StaffettaAtletiIscritti", "CodiceAtleta = '" & Atleta1 & "' and IdGaraLocalità = " & Me!IdGaraLocalità) > 0 Or Atleta1 = Atleta2 Or Atleta1 = Atleta3 Or Atleta1 = Atleta4 Then
                Beep
                MsgBox "Attenzione l'Atleta è gia inserito in altra staffetta", vbExclamation, "Codice Atleta duplicato"
            End If
            'If IsNull(SessoTxt) Or SessoTxt <> "Z" Then
            If SessoTxt <> "Z" Then
                SessoTxt = DLookup("Sesso", "MeetingAtleti", "CodiceAtleta = '" & Atleta1 & "'")
            End If
            CodSocietàTxt = DLookup("CodSocietà", "MeetingAtleti", "CodiceAtleta = '" & Atleta1 & "'")
            If Me.Valida And Me.NewRecord Then 'IsNull(IdGaraLocalitàTxt) Or IdGaraLocalitàTxt = "" Then
                ConteggioStaffette = DCount("IdGaraLocalità", "QGarePerLocalità", "Staffetta= -1")
                If Me.IdGaraLocalitàTxt = "" Or IsNull(Me.IdGaraLocalitàTxt) Then
                    If ConteggioStaffette > 1 Then
                        If Me.ImpostaTurno <> "" Then
                            IdGaraLocalitàTxt = DLookup("IdGaraLocalità", "QGarePerLocalità", "Sesso = '" & SessoTxt & "' and Staffetta= -1 and Turno = " & Me.ImpostaTurno)
                        Else
                            IdGaraLocalitàTxt = DLookup("IdGaraLocalità", "QGarePerLocalità", "Sesso = '" & SessoTxt & "' and Staffetta= -1")
                        End If
                    Else
                        IdGaraLocalitàTxt = DLookup("IdGaraLocalità", "QGarePerLocalità", "Staffetta= -1")
                    End If
                End If
            End If
            If IsNull(Me.SessoTxt) Or Me.SessoTxt = "" Then
                SessoTxt = DLookup("Sesso", "GareLocalità", "IdGaraLocalità = " & IdGaraLocalitàTxt)
            End If
            Atleta2.Enabled = True
            Atleta2.Requery
            Atleta3.Requery
            Atleta4.Requery
            Atleta2.SetFocus
            If Me!TipoAtleta1 = "M" Then
                If Età1 > 0 And Età2 > 0 And Età3 > 0 And Età4 > 0 Then
                    'Call AggCatStaffettaIscrizione
                    Me.CategoriaStaffetta = CatStaffettaIscrizioni(Me.AnnoNascita1, Me.AnnoNascita2, Me.AnnoNascita3, Me.AnnoNascita4, Me!Sesso1, Me!Sesso2, Me!Sesso3, Me!Sesso4, Me!TipoAtleta1)
                    CategoriaStaffettaTxt = Me!CategoriaStaffetta
                End If
                Me.Età1.Requery
                Me.Età1.Visible = True
                Me.Categoria1.Visible = False
            Else
                'Call CategoriaStaffettaAgonisti
                Me.CategoriaStaffetta = CatStaffettaIscrizioni(Me.AnnoNascita1, Me.AnnoNascita2, Me.AnnoNascita3, Me.AnnoNascita4, Me!Sesso1, Me!Sesso2, Me!Sesso3, Me!Sesso4, Me!TipoAtleta1)
                CategoriaStaffettaTxt = Me!CategoriaStaffetta
                Me.Età1.Visible = False
                Me.Categoria1.Visible = True
            End If
        End If
    'End If
End Sub
Private Sub Atleta1_Enter()
    Atleta1.Requery
End Sub
Private Sub Atleta2_AfterUpdate()
    'Dim LimiteInf As Integer
    If Me.Atleta2 = "" Then
        Me.Atleta2 = DLookup("Codicefittizio", "DimCodici")
    End If
    If Atleta2 = DLookup("Codicefittizio", "DimCodici") Then
        Atleta3.Enabled = True
        Atleta4.Enabled = True
        If Not Me.NewRecord Then
            CurrentDb.Execute "delete * from StaffettaAtletiIscritti where codiceAtleta = '" & Atleta2.OldValue & "' and IdgaraLocalità = " & Me!IdGaraLocalità
        End If
        Exit Sub
    End If
    'If Atleta2.OldValue <> Atleta2 Or Me.NewRecord Then
        CodiceAtleta2 = Atleta2
        If Not Me.NewRecord Then
            CurrentDb.Execute "delete * from StaffettaAtletiIscritti where codiceAtleta = '" & Atleta2.OldValue & "' and IdgaraLocalità = " & Me!IdGaraLocalità
        End If
        If Atleta2 <> "" And Not IsNull(Atleta2) Then

            If DCount("CodiceAtleta", "StaffettaAtletiIscritti", "CodiceAtleta = '" & Atleta2 & "' and IdGaraLocalità = " & Me!IdGaraLocalità) > 0 Or Atleta2 = Atleta1 Or Atleta2 = Atleta3 Or Atleta2 = Atleta4 Then
                Beep
                MsgBox "Attenzione l'Atleta è gia inserito in altra staffetta", vbExclamation, "Codice Atleta duplicato"
            End If
            Atleta3.Enabled = True
            Atleta3.Requery
            Atleta4.Requery
            If Me!TipoAtleta2 = "M" Then
                If Età1 > 0 And Età2 > 0 And Età3 > 0 And Età4 > 0 Then
                    'Call AggCatStaffettaIscrizione
                    Me.CategoriaStaffetta = CatStaffettaIscrizioni(Me.AnnoNascita1, Me.AnnoNascita2, Me.AnnoNascita3, Me.AnnoNascita4, Me!Sesso1, Me!Sesso2, Me!Sesso3, Me!Sesso4, Me!TipoAtleta1)
                    CategoriaStaffettaTxt = Me!CategoriaStaffetta
                End If
                Me.Età2.Visible = True
                Me.Categoria2.Visible = False
            Else
                'Call CategoriaStaffettaAgonisti
                Me.CategoriaStaffetta = CatStaffettaIscrizioni(Me.AnnoNascita1, Me.AnnoNascita2, Me.AnnoNascita3, Me.AnnoNascita4, Me!Sesso1, Me!Sesso2, Me!Sesso3, Me!Sesso4, Me!TipoAtleta1)
                CategoriaStaffettaTxt = Me!CategoriaStaffetta
                Me.Età2.Visible = False
                Me.Categoria2.Visible = True
            End If
        End If
    'End If
End Sub
Private Sub Atleta3_AfterUpdate()
    'Dim LimiteInf As Integer
    If Me.Atleta3 = "" Then
        Me.Atleta3 = DLookup("Codicefittizio", "DimCodici")
    End If
    If Atleta3 = DLookup("Codicefittizio", "DimCodici") Then
        Atleta4.Enabled = True
        If Not Me.NewRecord Then
            CurrentDb.Execute "delete * from StaffettaAtletiIscritti where codiceAtleta = '" & Atleta3.OldValue & "' and IdgaraLocalità = " & Me!IdGaraLocalità
        End If
        Exit Sub
    End If
    'If Atleta3.OldValue <> Atleta3 Or Me.NewRecord Then
        CodiceAtleta3 = Atleta3
        If Not Me.NewRecord Then
            CurrentDb.Execute "delete * from StaffettaAtletiIscritti where codiceAtleta = '" & Atleta3.OldValue & "' and IdgaraLocalità = " & Me!IdGaraLocalità
        End If
        If Atleta3 <> "" And Not IsNull(Atleta3) Then

            If DCount("CodiceAtleta", "StaffettaAtletiIscritti", "CodiceAtleta = '" & Atleta3 & "' and IdGaraLocalità = " & Me!IdGaraLocalità) > 0 Or Atleta3 = Atleta1 Or Atleta3 = Atleta2 Or Atleta3 = Atleta4 Then
                Beep
                MsgBox "Attenzione l'Atleta è gia inserito in altra staffetta", vbExclamation, "Codice Atleta duplicato"
            End If
            Atleta4.Enabled = True
            Atleta4.Requery
            If Me!TipoAtleta1 = "M" Then
                If Età1 > 0 And Età2 > 0 And Età3 > 0 And Età4 > 0 Then
                    'Call AggCatStaffettaIscrizione
                    Me.CategoriaStaffetta = CatStaffettaIscrizioni(Me.AnnoNascita1, Me.AnnoNascita2, Me.AnnoNascita3, Me.AnnoNascita4, Me!Sesso1, Me!Sesso2, Me!Sesso3, Me!Sesso4, Me!TipoAtleta1)
                    CategoriaStaffettaTxt = Me!CategoriaStaffetta
                End If
                Me.Età3.Visible = True
                Me.Categoria3.Visible = False
            Else
                'Call CategoriaStaffettaAgonisti
                Me.CategoriaStaffetta = CatStaffettaIscrizioni(Me.AnnoNascita1, Me.AnnoNascita2, Me.AnnoNascita3, Me.AnnoNascita4, Me!Sesso1, Me!Sesso2, Me!Sesso3, Me!Sesso4, Me!TipoAtleta1)
                CategoriaStaffettaTxt = Me!CategoriaStaffetta
                Me.Età3.Visible = False
                Me.Categoria3.Visible = True
            End If
        End If
    'End If
End Sub
Private Sub Atleta4_AfterUpdate()
    'Dim LimiteInf As Integer
    If Me.Atleta4 = "" Then
        Me.Atleta4 = DLookup("Codicefittizio", "DimCodici")
    End If
    If Atleta4 = DLookup("Codicefittizio", "DimCodici") Then
        If Not Me.NewRecord Then
            CurrentDb.Execute "delete * from StaffettaAtletiIscritti where codiceAtleta = '" & Atleta4.OldValue & "' and IdgaraLocalità = " & Me!IdGaraLocalità
        End If
        Exit Sub
    End If
    'If Atleta4.OldValue <> Atleta4 Or Me.NewRecord Then
        CodiceAtleta4 = Atleta4
        If Not Me.NewRecord Then
            CurrentDb.Execute "delete * from StaffettaAtletiIscritti where codiceAtleta = '" & Atleta4.OldValue & "' and IdgaraLocalità = " & Me!IdGaraLocalità
        End If
        If Atleta4 <> "" And Not IsNull(Atleta4) Then

            If DCount("CodiceAtleta", "StaffettaAtletiIscritti", "CodiceAtleta = '" & Atleta4 & "' and IdGaraLocalità = " & Me!IdGaraLocalità) > 0 Or Atleta4 = Atleta1 Or Atleta4 = Atleta2 Or Atleta4 = Atleta3 Then
                Beep
            End If
            If Me!TipoAtleta1 = "M" Then
                If Età1 > 0 And Età2 > 0 And Età3 > 0 And Età4 > 0 Then
                    'Call AggCatStaffettaIscrizione
                    Me.CategoriaStaffetta = CatStaffettaIscrizioni(Me.AnnoNascita1, Me.AnnoNascita2, Me.AnnoNascita3, Me.AnnoNascita4, Me!Sesso1, Me!Sesso2, Me!Sesso3, Me!Sesso4, Me!TipoAtleta1)
                    CategoriaStaffettaTxt = Me!CategoriaStaffetta
                End If
                Me.Età4.Visible = True
                Me.Categoria4.Visible = False
            Else
                'Call CategoriaStaffettaAgonisti
                Me.CategoriaStaffetta = CatStaffettaIscrizioni(Me.AnnoNascita1, Me.AnnoNascita2, Me.AnnoNascita3, Me.AnnoNascita4, Me!Sesso1, Me!Sesso2, Me!Sesso3, Me!Sesso4, Me!TipoAtleta1)
                CategoriaStaffettaTxt = Me!CategoriaStaffetta
                Me.Età4.Visible = False
                Me.Categoria4.Visible = True
            End If
        End If
    'End If
End Sub
Private Sub Cancella_Click()
On Error GoTo Err_Cancella_Click
    If Me.NewRecord Then
        SendKeys "{ESC}"
        Exit Sub
    End If
    Dim rcs As Object
    Set rcs = CreateObject("ADODB.Recordset")   ' late binding (era: As New ADODB.Recordset)
    Dim risposta As Integer
    Dim sqlTxt As String
    sqlTxt = "SELECT Staffette.* FROM Staffette " & _
    "WHERE Staffette.IdGaraLocalità=" & Me.IdGaraLocalità & _
    " AND Staffette.Registrazione=" & Me.Registrazione & " AND Staffette.EsitoGara=1"
    rcs.Open sqlTxt, CurrentProject.Connection, adOpenKeyset, adLockOptimistic
    If Not rcs.EOF Then
        risposta = MsgBox("ATTENZIONE!!!" & vbCrLf & vbCrLf & "LA STAFFETTA RISULTA GIA' EFFETTUATA " & _
                    "CONFERMANDO LA CANCELLAZIONE E' NECESSARIO RIELABORARE LE CLASSIFICHE", vbExclamation + vbOKCancel + vbDefaultButton2, "CONFERMA CANCELLAZIONE")
        If risposta = vbOK Then
            DoCmd.SetWarnings False
            DoCmd.RunCommand acCmdDeleteRecord
            DoCmd.SetWarnings True
            CurrentDb.Execute "delete * from StaffettaAtletiIscritti where codiceAtleta = '" & Atleta1 & "' and IdgaraLocalità = " & Me!IdGaraLocalità
            CurrentDb.Execute "delete * from StaffettaAtletiIscritti where codiceAtleta = '" & Atleta2 & "' and IdgaraLocalità = " & Me!IdGaraLocalità
            CurrentDb.Execute "delete * from StaffettaAtletiIscritti where codiceAtleta = '" & Atleta3 & "' and IdgaraLocalità = " & Me!IdGaraLocalità
            CurrentDb.Execute "delete * from StaffettaAtletiIscritti where codiceAtleta = '" & Atleta4 & "' and IdgaraLocalità = " & Me!IdGaraLocalità
        End If
    Else
        risposta = MsgBox("ATTENZIONE!!!" & vbCrLf & "CONFERMATE " & _
            "LA CANCELLAZIONE DELLA STAFFETTA", vbExclamation + vbOKCancel + vbDefaultButton2, "CONFERMA CANCELLAZIONE")
        If risposta = vbOK Then
            DoCmd.SetWarnings False
            DoCmd.RunCommand acCmdDeleteRecord
            DoCmd.SetWarnings True
            CurrentDb.Execute "delete * from StaffettaAtletiIscritti where codiceAtleta = '" & Atleta1 & "' and IdgaraLocalità = " & Me!IdGaraLocalità
            CurrentDb.Execute "delete * from StaffettaAtletiIscritti where codiceAtleta = '" & Atleta2 & "' and IdgaraLocalità = " & Me!IdGaraLocalità
            CurrentDb.Execute "delete * from StaffettaAtletiIscritti where codiceAtleta = '" & Atleta3 & "' and IdgaraLocalità = " & Me!IdGaraLocalità
            CurrentDb.Execute "delete * from StaffettaAtletiIscritti where codiceAtleta = '" & Atleta4 & "' and IdgaraLocalità = " & Me!IdGaraLocalità
        End If
    End If
Exit_Cancella_Click:
    Exit Sub
Err_Cancella_Click:
    GestisciErrore "Cancella_Click"   ' revisione: messaggio + registro + ripristino avvisi (era: MsgBox Error$)
    Resume Exit_Cancella_Click
End Sub
Private Sub CentGTxt_AfterUpdate()
    If mID$(CentTxt, 1, 1) = "0" Then
        Cent = CInt(CentTxt)
    Else
        If Len(CentTxt) > 1 Then
            Cent = CInt(CentTxt)
        Else
            Cent = CInt(CentTxt) * 10
            CentTxt = Cent
        End If
    End If
End Sub
Private Sub CategoriaStaffettaTxt_AfterUpdate()
    If Not Me.NewRecord Then
        Me!CategoriaStaffetta = CategoriaStaffettaTxt
    End If
End Sub
Private Sub CategoriaStaffettaTxt_Enter()
    Dim LimiteInf As Integer
    If Me!TipoAtleta1 = "M" Then
        If Età1 > 0 And Età2 > 0 And Età3 > 0 And Età4 > 0 Then
            LimiteInf = Età1 + Età2 + Età3 + Età4
            If Forms!inizio!Comitato = "Uisp" Then
                Select Case LimiteInf
                    Case 68 To 79
                        CategoriaStaffettaTxt = 79
                    Case 80 To 119
                        CategoriaStaffettaTxt = 119
                    Case 120 To 159
                        CategoriaStaffettaTxt = 159
                    Case 160 To 199
                        CategoriaStaffettaTxt = 199
                    Case 200 To 239
                        CategoriaStaffettaTxt = 239
                    Case 240 To 279
                        CategoriaStaffettaTxt = 279
                    Case 280 To 319
                        CategoriaStaffettaTxt = 319
                    Case 320 To 359
                        CategoriaStaffettaTxt = 359
                    Case 360 To 399
                        CategoriaStaffettaTxt = 399
                End Select
            Else
                Select Case LimiteInf
                    Case 80 To 99
                        CategoriaStaffettaTxt = 99
                    Case 100 To 119
                        CategoriaStaffettaTxt = 119
                    Case 120 To 159
                        CategoriaStaffettaTxt = 159
                    Case 160 To 199
                        CategoriaStaffettaTxt = 199
                    Case 200 To 239
                        CategoriaStaffettaTxt = 239
                    Case 240 To 279
                        CategoriaStaffettaTxt = 279
                    Case 280 To 319
                        CategoriaStaffettaTxt = 319
                    Case 320 To 359
                        CategoriaStaffettaTxt = 359
                    Case 360 To 399
                        CategoriaStaffettaTxt = 399
                End Select
            End If
        End If
    End If
End Sub

Private Sub CercaRegistrazione_AfterUpdate()

    Dim Messaggio As String
    On Error Resume Next
    DoCmd.RunCommand acCmdSaveRecord
    On Error GoTo 0
    If Not IsNull(CercaRegistrazione) Then
        CercaSocieta = ""
        Me.ImpostaTurno = ""
        Me.FilterOn = False
        Me.RecordsetClone.FindFirst "Registrazione = " & CercaRegistrazione
        If Me.RecordsetClone.NoMatch Then
            Messaggio = "Codice di registrazione errato o non presente nella gara selezionata (controllare l'impostazione gara)"
            Beep
            MsgBox Messaggio
            CercaRegistrazione.SetFocus
        Else
            Me.Bookmark = RecordsetClone.Bookmark
            'CercaRegistrazione = ""
        End If
    End If
End Sub
Private Sub CercaRegistrazione_Enter()
    DoCmd.RunCommand acCmdSaveRecord
End Sub
Private Sub CercaSocieta_AfterUpdate()
    On Error Resume Next
    DoCmd.RunCommand acCmdSaveRecord
    On Error GoTo 0
    If IsNull(Me.ImpostaTurno) Or Me.ImpostaTurno = "" Then
        Me.Filter = "Società like ""*" & CercaSocieta & "*"""
    Else
        Me.Filter = "Società like ""*" & CercaSocieta & "*"" and Turno = " & Me.ImpostaTurno
    End If
    Me.FilterOn = True
    CercaRegistrazione = ""
End Sub

Private Sub CodSocietàTxt_Exit(Cancel As Integer)
    If IsNull(CodSocietà) Or CodSocietà <> CodSocietàTxt Then
        Dim risposta As Integer
        CodiceAtleta1.Requery
        CodiceAtleta2.Requery
        CodiceAtleta3.Requery
        CodiceAtleta4.Requery
        If Not IsNull(CodSocietàTxt) And CodSocietàTxt <> "" Then
            If IsNull(Atleta1) Then
                Atleta1 = DLookup("Codicefittizio", "DimCodici")
                Atleta2 = Atleta1
                Atleta3 = Atleta1
                Atleta4 = Atleta1
                Atleta2.Enabled = True
                Atleta3.Enabled = True
                Atleta4.Enabled = True
                On Error Resume Next
                SessoTxt = DLookup("Sesso", "GareLocalità", "IdgaraLocalità = " & IdGaraLocalitàTxt)
                On Error GoTo 0
                IdGaraLocalitàTxt = DLookup("IdGaraLocalità", "QGarePerLocalità", "Sesso = '" & SessoTxt & "' and IdGara = '" & IdGaraLocalitàTxt.Column(2) & "'")
                CategoriaStaffettaTxt.TabStop = True
                SessoTxt.TabStop = True
                CodSocietà = CodSocietàTxt
            ElseIf Valida And DLookup("CodSocietà", "MeetingAtleti", "CodiceAtleta = '" & Atleta1 & "'") <> CodSocietàTxt And Atleta1 <> DLookup("Codicefittizio", "DimCodici") And Atleta2 <> DLookup("Codicefittizio", "DimCodici") And Atleta3 <> DLookup("Codicefittizio", "DimCodici") And Atleta4 <> DLookup("Codicefittizio", "DimCodici") Then
                Beep
                risposta = MsgBox("La società non corrisponde alla scelta degli Atleti" & vbCrLf & "la staffetta sarà iscritta fuori gara." & vbCr & vbLf & "Premere 'OK' per accettare o 'Annulla' per ripetere l'inserimento", vbCritical + vbDefaultButton2 + vbOKCancel, "Società non valida")
                If risposta = vbOK Then
                    Valida = False
                    CodSocietà = CodSocietàTxt
                    CategoriaStaffettaTxt.TabStop = True
                    SessoTxt.TabStop = True
                Else
                    CodSocietàTxt = DLookup("CodSocietà", "MeetingAtleti", "CodiceAtleta = '" & Atleta1 & "'")
                    Atleta1.SetFocus
                End If
            Else
                CodSocietà = CodSocietàTxt
            End If
        End If
    End If

End Sub

Private Sub CodSocietàTxt_NotInList(NewData As String, Response As Integer)
    DoCmd.CancelEvent
    Response = acDataErrContinue
    DoCmd.OpenForm "SceltaSocietà", , , "Società Like ""*" & NewData & "*""", , acDialog, Me.Name & ";" & "CodSocietàTxt"
    Me.CodSocietàTxt = Forms!SceltaSocietà!CodSocietà
    DoCmd.Close acForm, "sceltaSocietà"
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

Private Sub FiltraDuplicati_Click()
    DoCmd.SetWarnings False
    If Me.RecordSource = "MeetingStaffette" Then
        DoCmd.OpenQuery "cmdCreaStaffette_Duplicate"
    End If
    If DCount("CodSocietà", "Staffette_Duplicate") > 0 Then
        Me.RecordSource = "MeetingStaffette_Duplicati"
        Me.ImpostaTurno = ""
        Me.CercaRegistrazione = ""
        Me.CercaSocieta = ""
    Else
        MsgBox "NON RISULTANO STEFFETTE DUPLICATE", vbInformation + vbOKOnly, "NESSUN DUPLICATO"
        Me.CercaRegistrazione.SetFocus
    End If
End Sub

Private Sub Form_Activate()
    VisualizzaLocalità = Forms!ImpostaLocalitàMeeting!CercaLocalità.Column(1) & " - T" & Forms!ImpostaLocalitàMeeting!Turno
    On Error Resume Next
    Atleta1.Requery
    Atleta2.Requery
    Atleta3.Requery
    Atleta4.Requery
End Sub

Private Sub Form_BeforeUpdate(Cancel As Integer)
    Dim Messaggio As String
    Dim i As Integer
    Dim risposta As Integer
    Dim sqlTxt As String
    Dim ConteggioStaffette As Integer
    Dim db As Object
    Dim QdfConteggioStaffette As Object
    Dim RcsConteggioStaffette As Object
    Dim RcsAtletiStaffetta As Object
    Dim nomeCampo As String

    If Me.TempoStaffetta > 0 Then
        Beep
        risposta = MsgBox("Attenzione!!!" & vbCrLf & "La staffetta risulta gia registrata come gara effettuata." & vbCrLf & "Vuoi effettivamente salvare le modifiche inserite?", vbCritical + vbOKCancel + vbDefaultButton2, "Conferma modifiche")
        If risposta = vbCancel Then
            Me.Undo
            CategoriaStaffettaTxt = CategoriaStaffetta
            SessoTxt = Sesso
            CodSocietàTxt = CodSocietà
            IdGaraLocalitàTxt = IdGaraLocalità
            RegistrazioneTxt = Me.Registrazione
            DoCmd.CancelEvent
            Exit Sub
        End If
    End If
    If SessoTxt <> "Z" And Me.Valida And Me.CodiceAtleta1 <> DLookup("CodiceFittizio", "DimCodici") Then
        SessoTxt = DLookup("Sesso", "MeetingAtleti", "CodiceAtleta = '" & Atleta1 & "'")
    End If
    If IsNull(Atleta1) Or Atleta1 = "" Then
        Atleta1 = DLookup("CodiceFittizio", "DimCodici")
    End If
    If IsNull(Atleta2) And Not IsNull(Atleta1) Then
        Atleta2 = DLookup("CodiceFittizio", "DimCodici")
    End If
    If IsNull(Atleta3) And Not IsNull(Atleta1) Then
        Atleta3 = DLookup("CodiceFittizio", "DimCodici")
    End If
    If IsNull(Atleta4) And Not IsNull(Atleta1) Then
        Atleta4 = DLookup("CodiceFittizio", "DimCodici")
    End If
    If IdGaraLocalitàTxt = "" Then
        DoCmd.CancelEvent
        Beep
        Messaggio = "Compilare il campo Gara, oppure premere 'ESC' per annullare i dati inseriti."
        risposta = MsgBox(Messaggio, vbOKOnly, "Campo Gara non compilato")
        Exit Sub
    End If
    If CodSocietàTxt = "" Then
        DoCmd.CancelEvent
        Beep
        Messaggio = "Compilare il campo Società, oppure premere 'ESC' per annullare i dati inseriti."
        risposta = MsgBox(Messaggio, vbOKOnly, "Campo Società non compilato")
        Exit Sub
    End If
    If CategoriaStaffettaTxt = "" Then
        DoCmd.CancelEvent
        Beep
        Messaggio = "Compilare il campo Categoria, oppure premere 'ESC' per annullare i dati inseriti."
        risposta = MsgBox(Messaggio, vbOKOnly, "Campo Categoria non compilato")
        Exit Sub
    End If
    If SessoTxt = "" Then
        DoCmd.CancelEvent
        Beep
        Messaggio = "Compilare il campo Sesso, oppure premere 'ESC' per annullare i dati inseriti."
        risposta = MsgBox(Messaggio, vbOKOnly, "Campo Sesso non compilato")
        Exit Sub
    End If
    Set db = CurrentDb()
    If Me.ImpostaTurno <> "" Then
        IdGaraLocalitàTxt = DLookup("IdGaraLocalità", "QGarePerLocalità", "Sesso = '" & SessoTxt & "' and IdGara = '" & IdGaraLocalitàTxt.Column(2) & "' and Turno = " & Me.ImpostaTurno)
    Else
        IdGaraLocalitàTxt = DLookup("IdGaraLocalità", "QGarePerLocalità", "Sesso = '" & SessoTxt & "' and IdGara = '" & IdGaraLocalitàTxt.Column(2) & "'")
    End If
    'IdGaraLocalitàTxt = DLookup("IdGaraLocalità", "QGarePerLocalità", "Sesso = '" & SessoTxt & "' and IdGara = '" & IdGaraLocalitàTxt.Column(2) & "'")
    'Me!IdLocalità = Forms!ImpostaLocalitàMeeting!CercaLocalità
    Me!Sesso = SessoTxt
    Me!CodSocietà = CodSocietàTxt
    Me!CategoriaStaffetta = CategoriaStaffettaTxt
    Me!IdGaraLocalità = IdGaraLocalitàTxt

    If Valida Then
        sqlTxt = "SELECT Count(Staffette.IdGaraLocalità) AS Conteggio"
        sqlTxt = sqlTxt & " FROM GareLocalità INNER JOIN Staffette ON GareLocalità.IdgaraLocalità = Staffette.IdGaraLocalità"
        sqlTxt = sqlTxt & " WHERE Staffette.CodSocietà = '" & CodSocietàTxt & "' AND GareLocalità.IdgaraLocalità = " & IdGaraLocalitàTxt & " and Staffette.CategoriaStaffetta = """ & Me.CategoriaStaffettaTxt & """"
        'Set QdfConteggioStaffette = Db.CreateQueryDef("", SqlTxt)
        'Set RcsConteggioStaffette = QdfConteggioStaffette.OpenRecordset()
        Set RcsConteggioStaffette = db.OpenRecordset(sqlTxt)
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
         ElseIf Me!CategoriaStaffetta.OldValue <> Me!CategoriaStaffetta Or Me!Sesso.OldValue <> Me!Sesso Or Me!Valida.OldValue <> Me!Valida Then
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
        End If
    End If
    If Me.NewRecord Then
        Me.ProgressivoStaffette = Me.ProgressivoStaffette + 1 'DLookup("UltimaReg", "qryUltimaRegStaffetta") + 1
        Me.Registrazione = Me.ProgressivoStaffette
    End If
    DoCmd.SetWarnings False
    Set db = CurrentDb()
    Set RcsAtletiStaffetta = db.OpenRecordset("StaffettaAtletiIscritti")
    On Error Resume Next
    For i = 1 To 4
        nomeCampo = "Atleta" & i
        If Me(nomeCampo) <> DLookup("CodiceFittizio", "DimCodici") Then
            RcsAtletiStaffetta.AddNew
            RcsAtletiStaffetta!IdGaraLocalità = Me!IdGaraLocalità
            RcsAtletiStaffetta!CodiceAtleta = Me(nomeCampo)
            RcsAtletiStaffetta.Update
        End If
    Next i
    DoCmd.SetWarnings True
    RcsAtletiStaffetta.Close
    db.Close
End Sub

Private Sub Form_Close()
    DoCmd.SetWarnings False
    CurrentDb.Execute "delete * from atletiIscrivibili"
    CurrentDb.Execute "delete * from SocietaIscrivibili"
    If Not IsNull(Me.OpenArgs) Then
        DoCmd.OpenForm (Me.OpenArgs)
    Else
        DoCmd.OpenForm "Inizio"
    End If
    DoCmd.SetWarnings True
End Sub
Private Sub Form_Current()
    CentTxt = Cent
    If Not Me.NewRecord Then
        CodSocietàTxt = Me!CodSocietà
        SessoTxt = Me!Sesso
        CategoriaStaffettaTxt = Me!CategoriaStaffetta
        RegistrazioneTxt = Me.Registrazione
        IdGaraLocalitàTxt = Me!IdGaraLocalità
        Atleta2.Enabled = True
        Atleta3.Enabled = True
        Atleta4.Enabled = True
        If Me!TipoAtleta1 = "M" Then
            Me.Età1.Visible = True
            Me.Età2.Visible = True
            Me.Età3.Visible = True
            Me.Età4.Visible = True
            Me.Categoria1.Visible = False
            Me.Categoria2.Visible = False
            Me.Categoria3.Visible = False
            Me.Categoria4.Visible = False
        Else
            Me.Età1.Visible = False
            Me.Età2.Visible = False
            Me.Età3.Visible = False
            Me.Età4.Visible = False
            Me.Categoria1.Visible = True
            Me.Categoria2.Visible = True
            Me.Categoria3.Visible = True
            Me.Categoria4.Visible = True
        End If
    Else
        RegistrazioneTxt = DLookup("ProgressivoStaffette", "Località", "IdLocalità = " & Forms!ImpostaLocalitàMeeting!CercaLocalità) + 1
        CodSocietàTxt = ""
        CategoriaStaffettaTxt = ""
        'SessoTxt = ""
        Atleta2.Enabled = False
        Atleta3.Enabled = False
        Atleta4.Enabled = False
        If IsNull(IdGaraLocalitàTxt) Or IdGaraLocalitàTxt = "" Then
            IdGaraLocalitàTxt = DLookup("IdGaraLocalità", "QGarePerLocalità", "Staffetta = -1 and Turno = " & Forms!ImpostaLocalitàMeeting!Turno)
        End If
        If IsNull(Me.SessoTxt) Then
            Me.SessoTxt = Me.IdGaraLocalitàTxt.Column(3)
        End If
    End If
    Atleta1.Requery
    Atleta2.Requery
    Atleta3.Requery
    Atleta4.Requery
    CodSocietàTxt.SetFocus
End Sub

Private Sub Form_Deactivate()
    On Error Resume Next
    DoCmd.DoMenuItem acFormBar, acRecordsMenu, acSaveRecord, , acMenuVer70
End Sub

Private Sub IdGaraLocalitàTxt_AfterUpdate()
    SessoTxt = DLookup("Sesso", "GareLocalità", "IdgaraLocalità = " & IdGaraLocalitàTxt)
    If Not Me.NewRecord Then
        Me!Sesso = SessoTxt
        Me!IdGaraLocalità = IdGaraLocalitàTxt
    End If
End Sub

Private Sub ImpostaSesso_AfterUpdate()
    On Error Resume Next
    DoCmd.RunCommand acCmdSaveRecord
    On Error GoTo 0
    If Not IsNull(Me.ImpostaSesso) And Me.ImpostaSesso <> "" Then
        If IsNull(Me.ImpostaTurno) Or Me.ImpostaTurno = "" Then
            Me.Filter = "Sesso = '" & ImpostaSesso & "' and Società like '*" & CercaSocieta & "*'"
        Else
            Me.Filter = "Sesso = '" & ImpostaSesso & "' and Società like '*" & CercaSocieta & "*' and Turno = " & Me.ImpostaTurno
        End If
    Else
        If IsNull(Me.ImpostaTurno) Or Me.ImpostaTurno = "" Then
            Me.Filter = "Società like '*" & CercaSocieta & "*'"
        Else
            Me.Filter = "Società like '*" & CercaSocieta & "*' and Turno = " & Me.ImpostaTurno
        End If
    End If
    Me.FilterOn = True
    Me.CercaRegistrazione = ""
End Sub

Private Sub ImpostaTurno_AfterUpdate()
    Me.Undo
    Me.CercaSocieta.Requery
    If Not IsNull(Me.ImpostaTurno) And Me.ImpostaTurno <> "" Then
        Me.CercaRegistrazione = ""
        Me.ImpostaSesso = ""
        If IsNull(Me.CercaSocieta) Or Me.CercaSocieta = "" Then
            Me.Filter = "Turno = " & Me.ImpostaTurno
        Else
            Me.Filter = "Società like '*" & CercaSocieta & "*' and Turno = " & Me.ImpostaTurno
        End If
    Else
        Me.Filter = "Società like '*" & CercaSocieta & "*'"
    End If
    Me.FilterOn = True
    Me.IdGaraLocalitàTxt.Requery
    Me.ImpostaTurno.SetFocus
    Me.CodSocietàTxt.SetFocus
End Sub

Private Sub SessoTxt_AfterUpdate()
On Error GoTo Error_SessoTxt_AfterUpdate_AfterUpdate
    If Not IsNull(SessoTxt) And SessoTxt <> "" Then
        If Not IsNull(IdGaraLocalitàTxt) And IdGaraLocalitàTxt <> "" Then
            If IsNull(DLookup("IdGaraLocalità", "QGarePerLocalità", "Sesso = '" & SessoTxt & "' and IdGara = '" & IdGaraLocalitàTxt.Column(2) & "'")) Then
                DoCmd.CancelEvent
                MsgBox "ATTENZIONE!!!" & vbCrLf & "il valori del campo SESSO molto probabilmente è incongruente con la gara selezionata. Prima di procedere al salvataggio verificare i valori inseriti", vbOKOnly + vbCritical, "Incongruenza"
                Exit Sub
            Else
                Me!Sesso = SessoTxt
                IdGaraLocalitàTxt = DLookup("IdGaraLocalità", "QGarePerLocalità", "Sesso = '" & SessoTxt & "' and IdGara = '" & IdGaraLocalitàTxt.Column(2) & "'")
            End If
        End If
    End If
Exit_SessoTxt_AfterUpdate_AfterUpdate:
    Exit Sub
Error_SessoTxt_AfterUpdate_AfterUpdate:
    Resume Next
End Sub
Private Sub StampaCartellino_Click()
    Dim DocName As String
    Dim FinestraDialogo As Integer
    Dim Messaggio As String
    Dim risposta As Integer

    DocName = "StampaCartelliniStaff"
    'Me.Visible = False
    Const MB_OK = 0, MB_OKCANCEL = 1            ' Definisce i pulsanti.
    Const MB_YesNoCancel = 3, MB_YESNO = 4
    Const MB_ICONSTOP = 16, MB_ICONQUESTION = 32        ' Definisce le icone.
    Const MB_ICONEXCLAMATION = 48, MB_ICONINFORMATION = 64
    Const MB_DEFBUTTON2 = 256, IDYES = 6, IDNO = 7, IDCANC = 2 ' Definisce altre costanti.
    FinestraDialogo = MB_OKCANCEL + MB_ICONEXCLAMATION
    Messaggio = "Alloggiare i cartellini nel caricatore, quando pronti premere Invio"
    Beep
    risposta = MsgBox(Messaggio, FinestraDialogo, "Avviso di Stampa")
    If risposta <> IDCANC Then
        DoCmd.OpenReport DocName, acViewPreview ', , "Registrazione >= " & Registrazione
    End If
End Sub

Private Sub Valida_AfterUpdate()
    'If Not Valida Then
        'CategoriaStaffettaTxt.Locked = False
        'SessoTxt.Locked = False
        'CodSocietàTxt.Locked = False
        'IdGaraLocalitàTxt.Locked = False
        'CodSocietàTxt = "TOS999999"
    'Else
        'CategoriaStaffettaTxt.Locked = True
        'SessoTxt.Locked = True
        'CodSocietàTxt.Locked = True
        'IdGaraLocalitàTxt.Locked = True
    'End If
        Atleta1.Requery
        Atleta2.Requery
        Atleta3.Requery
        Atleta4.Requery
End Sub
Private Sub AggCatStaffettaIscrizione()
    Dim LimiteInf As Integer
    If Età1 > 0 And Età2 > 0 And Età3 > 0 And Età4 > 0 Then
        LimiteInf = Età1 + Età2 + Età3 + Età4
        If Forms!inizio!Comitato = "Uisp" Then
            Select Case LimiteInf
                Case Is < 68
                    CategoriaStaffettaTxt = 67
                Case 68 To 79
                    CategoriaStaffettaTxt = 79
                Case 80 To 119
                    CategoriaStaffettaTxt = 119
                Case 120 To 159
                    CategoriaStaffettaTxt = 159
                Case 160 To 199
                    CategoriaStaffettaTxt = 199
                Case 200 To 239
                    CategoriaStaffettaTxt = 239
                Case 240 To 279
                    CategoriaStaffettaTxt = 279
                Case 280 To 319
                    CategoriaStaffettaTxt = 319
                Case 320 To 359
                    CategoriaStaffettaTxt = 359
                Case 360 To 399
                    CategoriaStaffettaTxt = 399
            End Select
        Else
            Select Case LimiteInf
                Case 80 To 99
                    CategoriaStaffettaTxt = 99
                Case 100 To 119
                    CategoriaStaffettaTxt = 119
                Case 120 To 159
                    CategoriaStaffettaTxt = 159
                Case 160 To 199
                    CategoriaStaffettaTxt = 199
                Case 200 To 239
                    CategoriaStaffettaTxt = 239
                Case 240 To 279
                    CategoriaStaffettaTxt = 279
                Case 280 To 319
                    CategoriaStaffettaTxt = 319
                Case 320 To 359
                    CategoriaStaffettaTxt = 359
                Case 360 To 399
                    CategoriaStaffettaTxt = 399
            End Select
        End If
    End If
End Sub
