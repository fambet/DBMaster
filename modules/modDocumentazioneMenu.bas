Attribute VB_Name = "modDocumentazioneMenu"
Option Compare Database
Option Explicit

Private Const msoControlButton As Long = 1
Private Const msoControlPopup As Long = 10

Public Function Menu_EsportaStrutturaMenuDBNuoto() As Boolean

    On Error GoTo GestioneErrore

    DoCmd.Hourglass True
    SysCmd acSysCmdSetStatus, "Esportazione struttura menu DBNuoto in corso. Attendere..."
    DoEvents

    Call EsportaStrutturaMenuDBNuoto

    SysCmd acSysCmdClearStatus
    DoCmd.Hourglass False

    Menu_EsportaStrutturaMenuDBNuoto = True
    Exit Function

GestioneErrore:
    On Error Resume Next
    SysCmd acSysCmdClearStatus
    DoCmd.Hourglass False

    MsgBox "Errore durante l'esportazione della struttura menu DBNuoto:" & vbCrLf & _
           Err.Number & " - " & Err.Description, vbExclamation

    Menu_EsportaStrutturaMenuDBNuoto = False

End Function


Public Sub EsportaStrutturaMenuDBNuoto(Optional ByVal percorsoFile As String = "")

    Call EsportaStrutturaCommandBar(NOME_BARRA_MENU, percorsoFile)

End Sub
Public Sub EsportaStrutturaCommandBar( _
    ByVal nomeBarra As String, _
    Optional ByVal percorsoFile As String = "")

    On Error GoTo GestioneErrore

    Dim cb As Object
    Dim f As Integer
    Dim sOut As String

    Set cb = Application.CommandBars(nomeBarra)

    If Len(Trim$(percorsoFile)) = 0 Then
        percorsoFile = CurrentProject.path & "\Struttura_Menu_" & _
                       nomeBarra & "_" & Format(Now, "yyyymmdd_hhnnss") & ".txt"
    End If

    sOut = ""
    sOut = sOut & "DOCUMENTAZIONE STRUTTURA MENU" & vbCrLf
    sOut = sOut & String(100, "=") & vbCrLf
    sOut = sOut & "Database: " & CurrentProject.FullName & vbCrLf
    sOut = sOut & "CommandBar: " & cb.Name & vbCrLf
    sOut = sOut & "Data esportazione: " & Format(Now, "dd/mm/yyyy hh:nn:ss") & vbCrLf
    sOut = sOut & "Visible: " & SiNoMenu(cb.Visible) & vbCrLf
    sOut = sOut & "Enabled: " & SiNoMenu(cb.Enabled) & vbCrLf
    sOut = sOut & "Protection: " & cb.Protection & vbCrLf
    sOut = sOut & String(100, "=") & vbCrLf & vbCrLf

    sOut = sOut & "STRUTTURA GERARCHICA" & vbCrLf
    sOut = sOut & String(100, "-") & vbCrLf & vbCrLf

    sOut = sOut & EsportaControlliMenu(cb.Controls, 0, cb.Name)

    f = FreeFile
    Open percorsoFile For Output As #f
    Print #f, sOut
    Close #f

    MsgBox "Struttura menu esportata correttamente:" & vbCrLf & _
           percorsoFile, vbInformation

    Exit Sub

GestioneErrore:
    On Error Resume Next
    If f <> 0 Then Close #f

    MsgBox "Errore durante l'esportazione della struttura menu." & vbCrLf & _
           "CommandBar: " & nomeBarra & vbCrLf & _
           "Errore " & Err.Number & " - " & Err.Description, vbExclamation

End Sub
Private Function EsportaControlliMenu( _
    ByVal controlli As Object, _
    ByVal Livello As Long, _
    ByVal percorsoPadre As String) As String

    Dim ctl As Object
    Dim figli As Object
    Dim sOut As String
    Dim indent As String
    Dim Caption As String
    Dim percorsoCorrente As String
    Dim tipoControllo As Long

    indent = String(Livello * 4, " ")

    On Error Resume Next

    For Each ctl In controlli

        Err.Clear

        Caption = SafeCaption(ctl)
        If Len(Trim$(Caption)) = 0 Then Caption = "(senza caption)"

        tipoControllo = SafeType(ctl)
        percorsoCorrente = percorsoPadre & " > " & NormalizzaCaptionMenu(Caption)

        sOut = sOut & indent & "- " & Caption & vbCrLf
        sOut = sOut & indent & "  Percorso: " & percorsoCorrente & vbCrLf
        sOut = sOut & indent & "  Tipo: " & NomeTipoControlloMenu(tipoControllo) & " (" & tipoControllo & ")" & vbCrLf
        sOut = sOut & indent & "  Index: " & SafeIndex(ctl) & vbCrLf
        sOut = sOut & indent & "  Id: " & SafeId(ctl) & vbCrLf
        sOut = sOut & indent & "  Tag: " & SafeTag(ctl) & vbCrLf

        If tipoControllo = msoControlButton Then
            sOut = sOut & indent & "  OnAction: " & SafeOnAction(ctl) & vbCrLf
        Else
            sOut = sOut & indent & "  OnAction: " & vbCrLf
        End If

        sOut = sOut & indent & "  Visible: " & SiNoMenu(SafeVisible(ctl)) & vbCrLf
        sOut = sOut & indent & "  Enabled: " & SiNoMenu(SafeEnabled(ctl)) & vbCrLf
        sOut = sOut & indent & "  BeginGroup: " & SiNoMenu(SafeBeginGroup(ctl)) & vbCrLf
        sOut = sOut & indent & "  TooltipText: " & SafeTooltipText(ctl) & vbCrLf
        sOut = sOut & indent & "  FaceId: " & SafeFaceId(ctl) & vbCrLf
        sOut = sOut & vbCrLf

        If tipoControllo = msoControlPopup Then

            Set figli = Nothing
            Set figli = SafeControls(ctl)

            If Not figli Is Nothing Then
                If figli.Count > 0 Then
                    sOut = sOut & EsportaControlliMenu(figli, Livello + 1, percorsoCorrente)
                End If
            End If

        End If

    Next ctl

    On Error GoTo 0

    EsportaControlliMenu = sOut

End Function
Private Function NomeTipoControlloMenu(ByVal Tipo As Long) As String

    Select Case Tipo
        Case msoControlButton
            NomeTipoControlloMenu = "Voce/Pulsante"
        Case msoControlPopup
            NomeTipoControlloMenu = "Popup/Sottomenu"
        Case Else
            NomeTipoControlloMenu = "Altro controllo"
    End Select

End Function


Private Function SiNoMenu(ByVal valore As Boolean) As String

    If valore Then
        SiNoMenu = "Sì"
    Else
        SiNoMenu = "No"
    End If

End Function


Private Function NormalizzaCaptionMenu(ByVal testo As String) As String

    testo = Replace(testo, "&", "")
    testo = Replace(testo, "...", "")
    testo = Trim$(testo)

    If Len(testo) = 0 Then
        testo = "(senza caption)"
    End If

    NormalizzaCaptionMenu = testo

End Function


Private Function GetLongPropertyMenu( _
    ByVal obj As Object, _
    ByVal nomeProprieta As String) As Long

    On Error GoTo GestioneErrore

    GetLongPropertyMenu = CLng(CallByName(obj, nomeProprieta, VbGet))
    Exit Function

GestioneErrore:
    GetLongPropertyMenu = 0

End Function
Private Function GetStringPropertyMenu( _
    ByVal obj As Object, _
    ByVal nomeProprieta As String) As String

    On Error GoTo GestioneErrore

    GetStringPropertyMenu = Nz(CallByName(obj, nomeProprieta, VbGet), "")
    Exit Function

GestioneErrore:
    GetStringPropertyMenu = ""

End Function
Private Function GetBoolPropertyMenu( _
    ByVal obj As Object, _
    ByVal nomeProprieta As String) As Boolean

    On Error GoTo GestioneErrore

    GetBoolPropertyMenu = CBool(CallByName(obj, nomeProprieta, VbGet))
    Exit Function

GestioneErrore:
    GetBoolPropertyMenu = False

End Function


Private Function GetControlsCountMenu(ByVal obj As Object) As Long

    On Error GoTo GestioneErrore

    GetControlsCountMenu = obj.Controls.Count
    Exit Function

GestioneErrore:
    GetControlsCountMenu = 0

End Function
Private Function SafeCaption(ByVal ctl As Object) As String
    On Error Resume Next
    SafeCaption = ctl.Caption
End Function

Private Function SafeType(ByVal ctl As Object) As Long
    On Error Resume Next
    SafeType = ctl.Type
End Function

Private Function SafeIndex(ByVal ctl As Object) As Long
    On Error Resume Next
    SafeIndex = ctl.index
End Function

Private Function SafeId(ByVal ctl As Object) As Long
    On Error Resume Next
    SafeId = ctl.Id
End Function

Private Function SafeTag(ByVal ctl As Object) As String
    On Error Resume Next
    SafeTag = ctl.tag
End Function

Private Function SafeOnAction(ByVal ctl As Object) As String
    On Error Resume Next
    SafeOnAction = ctl.onAction
End Function

Private Function SafeVisible(ByVal ctl As Object) As Boolean
    On Error Resume Next
    SafeVisible = ctl.Visible
End Function

Private Function SafeEnabled(ByVal ctl As Object) As Boolean
    On Error Resume Next
    SafeEnabled = ctl.Enabled
End Function

Private Function SafeBeginGroup(ByVal ctl As Object) As Boolean
    On Error Resume Next
    SafeBeginGroup = ctl.BeginGroup
End Function

Private Function SafeTooltipText(ByVal ctl As Object) As String
    On Error Resume Next
    SafeTooltipText = ctl.TooltipText
End Function

Private Function SafeFaceId(ByVal ctl As Object) As Long
    On Error Resume Next
    SafeFaceId = ctl.faceId
End Function

Private Function SafeControls(ByVal ctl As Object) As Object
    On Error Resume Next
    Set SafeControls = ctl.Controls
End Function
