Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

'Private Sub DataI_AfterUpdate()
    'Dim DataITemp
    'DataITemp = Format(DataI.Value, "mm/dd/yy")
    'DataI.DefaultValue = "#" & DataITemp & "#"
'End Sub

Private Sub Form_BeforeUpdate(Cancel As Integer)
    Dim filtro As String
    Dim TABELLA As String
    Dim risposta As Integer
    Dim NumRecord As Integer

    If Not IsNull(Turno) And Turno <> 0 Then
        Select Case Sesso
            Case "F"
                Sesso.DefaultValue = "M"
            Case "M"
                Sesso.DefaultValue = "F"
            Case Else


                Sesso.DefaultValue = Sesso.Value
        End Select
        Turno.DefaultValue = Turno.Value
        GaraNum.DefaultValue = GaraNum + 1
        IdGara.DefaultValue = """" & IdGara.Value & """"
        Vasca.DefaultValue = Vasca.Value
        Me.FlagPunteggio.DefaultValue = Me.FlagPunteggio.Value
        ClassificaPerAnno.DefaultValue = ClassificaPerAnno.Value
        Me.Corsie.DefaultValue = Me.Corsie.Value
        Me!Id = Me!IdGaraLocalità
    End If
    filtro = "[IdLocalità] = " & Me.IdLocalità & " and [Turno] = " & Me.Turno & " and [IdGara] = '" & Me.IdGara & "' and [Sesso] = '" & Me.Sesso & "' and [categoria] = '" & Me.Categoria & "' and [vasca] = " & Me.Vasca & " and [Livello] = '" & Me.Livello & "'"
    TABELLA = "GareLocalità"
    risposta = ControlloDuplicati(filtro, TABELLA)
    If Me.NewRecord Then
        NumRecord = 0
    Else
        NumRecord = 1
    End If
    If risposta > NumRecord Then
        Cancel = True
        MsgBox "ATTENZIONE!!!" & vbCrLf & "GARA GIA'' INSERITA", vbExclamation, "GARA DUPLICATA"
        Me.Undo
        Me.IdGara.SetFocus
    End If
End Sub

Private Sub Form_Delete(Cancel As Integer)
    Dim risposta As Integer
    risposta = MsgBox("ATTENZIONE" & vbCrLf & "Procedendo con l'eliminazione verranno eliminate anche tutte le iscrizioni correlate." & vbCrLf & "Premere 'OK' per confermare l'eliminazione o 'ANNULLA' per annullare", vbExclamation + vbOKCancel + vbDefaultButton2, "Eliminazione gare")
    If risposta = vbCancel Then
        Cancel = True
    End If
End Sub

Private Sub Form_Error(DataErr As Integer, Response As Integer)
    If DataErr = 3101 Then
        Response = acDataErrContinue
    End If
End Sub
Private Sub Form_Unload(Cancel As Integer)
On Error GoTo Err_Form_Unload
    If Not Me.RecordsetClone.EOF And Me!UnioneTurni Then
        Call AggiornaIdGareComuni(Me.IdLocalità)
    End If
Exit_Form_Unload:
    DoCmd.SetWarnings True
    Exit Sub
Err_Form_Unload:
    GestisciErrore "Form_Unload"   ' revisione: messaggio + registro + ripristino avvisi (era: MsgBox Err.Description)
    Resume Exit_Form_Unload
End Sub

Private Sub IdGara_MouseDown(Button As Integer, Shift As Integer, x As Single, y As Single)
    If Me.IdGara Like "aus*" And Button = acRightButton Then
        DoCmd.Close acForm, "DescPassaggiAustraliana"
        DoCmd.OpenForm "DescPassaggiAustraliana", acFormDS, , , acFormEdit, acWindowNormal
    End If
End Sub

Private Sub Sesso_Enter()
    Sesso.Requery
    If Me.NewRecord Then
        If Sesso.DefaultValue <> "" Then
            Sesso = Sesso.DefaultValue
        End If
    End If
End Sub
Private Sub Turno_Exit(Cancel As Integer)
    If Not IsNull(Turno) Then
        Periodo.Requery
        If Me.NewRecord Then
            If IsNull(Vasca.DefaultValue) Or Vasca.DefaultValue = "" Then
                Vasca = 25
            End If
        End If
    End If
End Sub
