Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database   'Utilizza il tipo di ordinamento del database per i confronti fra stringhe
Option Explicit
Dim risposta As Integer

Private Sub AnnoFuoriGara_AfterUpdate()
    Dim Anno1 As Integer
    Dim Anno2 As Integer
    Dim sqlTxt As String

    DoCmd.SetWarnings False
    Me.AnnoFuoriGaraOld = Me.AnnoFuoriGara.OldValue
    DoCmd.RunCommand acCmdSaveRecord
    If Me.AnnoFuoriGara > Me.AnnoFuoriGaraOld Then
        If SysCmd(acSysCmdGetObjectState, acForm, "ImpostaLocalitàMeeting") = acObjStateOpen Then
            Anno1 = Me.AnnoFuoriGaraOld
            Anno2 = Me.AnnoFuoriGara
            sqlTxt = "UPDATE MeetingIscrizioni INNER JOIN MeetingAtleti ON MeetingIscrizioni.CodiceAtleta = " & _
            "MeetingAtleti.CodiceAtleta SET MeetingIscrizioni.GaraValida = True WHERE MeetingAtleti.AnnoNascita " & _
            "Between " & Anno1 & " And " & Anno2 - 1 & " AND MeetingIscrizioni.IdLocalità = " & [Forms]![ImpostaLocalitàMeeting]![CercaLocalità]
            CurrentDb.Execute sqlTxt
            Me.AnnoFuoriGaraOld = Me.AnnoFuoriGara
            risposta = AggPuntiTabellari(1)
        End If
    Else
        If SysCmd(acSysCmdGetObjectState, acForm, "ImpostaLocalitàMeeting") = acObjStateOpen Then
            DoCmd.OpenQuery "cmdAggFuoriGara"
            risposta = AggPuntiTabellari(1)
        End If
        Me.AnnoFuoriGaraOld = Me.AnnoFuoriGara
    End If
End Sub



Private Sub Form_BeforeUpdate(Cancel As Integer)
    If IsNull(DataManifestazione) Then
        Beep
        DoCmd.CancelEvent
        MsgBox "Attenzione!!!." & vbCr & vbLf & "E' obbligatorio inserire la data di inizio manifetazione." & vbCr & vbLf & "Premere 'OK' per proseguire.", vbInformation, "Data manifestazione mancante"
        DataManifestazione.SetFocus
        Exit Sub
    End If
    If IsNull(TipoCampionato) Then
        Beep
        DoCmd.CancelEvent
        MsgBox "Attenzione!!!." & vbCr & vbLf & "E' obbligatorio inserire il Tipo Campionato." & vbCr & vbLf & "Premere 'OK' per proseguire.", vbInformation, "Tipo Campionato mancante"
        DataManifestazione.SetFocus
        Exit Sub
    End If
End Sub

Private Sub Form_Current()
    Descrizione.SetFocus
    If Not Me.NewRecord Then
        If IsNull(Me.AnnoFuoriGara) Or Me.AnnoFuoriGara = 0 Then
            Me.AnnoFuoriGara = impostaAnnoFuoriGara()
            Me.AnnoFuoriGaraOld = Me.AnnoFuoriGara
        End If
    End If
End Sub
Function impostaAnnoFuoriGara()
    Dim qdfAnno As Object
    Dim sqlTxt As String
    Dim rcs As Object

    sqlTxt = "SELECT Categorie.AnnoNascita FROM TempoBase INNER JOIN Categorie ON TempoBase.IdCategoria = Categorie.Categoria ORDER BY CInt(Categorie.Categoria), Categorie.AnnoNascita DESC"
    Set qdfAnno = CurrentDb.CreateQueryDef("", sqlTxt)
    Set rcs = qdfAnno.OpenRecordset()
    'If Forms!Inizio!Comitato = "FIN" Then
        'impostaAnnoFuoriGara = rcs!AnnoNascita + 6
    'Else
        impostaAnnoFuoriGara = rcs!AnnoNascita + 1
    'End If
    rcs.Close
    qdfAnno.Close
    Set rcs = Nothing
    Set qdfAnno = Nothing
End Function

Private Sub TipoCampionato_AfterUpdate()
    Dim risposta As Integer
    DoCmd.SetWarnings False
    DoCmd.RunCommand acCmdSaveRecord
    If SysCmd(acSysCmdGetObjectState, acForm, "ImpostaLocalitàMeeting") = acObjStateOpen Then
        If Me.TipoCampionato = 2 Then
            DoCmd.OpenQuery "cmdAggFuoriGaraRegionali"
        Else
            DoCmd.OpenQuery "cmdAggFuoriGaraRegionaliReset"
            DoCmd.OpenQuery "cmdAggFuoriGara"
        End If
        risposta = AggPuntiTabellari()
    End If
End Sub
