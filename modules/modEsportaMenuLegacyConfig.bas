Attribute VB_Name = "modEsportaMenuLegacyConfig"
Option Compare Database
Option Explicit

Private Const msoControlButton As Long = 1
Private Const msoControlPopup As Long = 10

Public Sub EsportaMenuLegacyInCSV( _
    Optional ByVal nomeBarra As String = "Barra menu DBNuoto", _
    Optional ByVal percorsoFile As String = "")

    On Error GoTo GestioneErrore

    Dim cb As Object
    Dim f As Integer
    Dim Intestazione As String

    Set cb = Application.CommandBars(nomeBarra)

    If Len(Trim$(percorsoFile)) = 0 Then
        percorsoFile = CurrentProject.path & "\MenuLegacyConfig_" & _
                       PulisciNomeFile(nomeBarra) & "_" & _
                       Format(Now, "yyyymmdd_hhnnss") & ".csv"
    End If

    f = FreeFile
    Open percorsoFile For Output As #f

    Intestazione = ""
    Intestazione = Intestazione & "IdEsportazione;"
    Intestazione = Intestazione & "DataEsportazione;"
    Intestazione = Intestazione & "NomeBarra;"
    Intestazione = Intestazione & "Livello;"
    Intestazione = Intestazione & "Indice;"
    Intestazione = Intestazione & "IdControllo;"
    Intestazione = Intestazione & "TipoControllo;"
    Intestazione = Intestazione & "TipoControlloCodice;"
    Intestazione = Intestazione & "Caption;"
    Intestazione = Intestazione & "CaptionPulita;"
    Intestazione = Intestazione & "MenuPrincipale;"
    Intestazione = Intestazione & "PercorsoCompleto;"
    Intestazione = Intestazione & "PercorsoPopup;"
    Intestazione = Intestazione & "TagVoce;"
    Intestazione = Intestazione & "OnAction;"
    Intestazione = Intestazione & "NomeFunzione;"
    Intestazione = Intestazione & "ArgomentiFunzione;"
    Intestazione = Intestazione & "Visible;"
    Intestazione = Intestazione & "Enabled;"
    Intestazione = Intestazione & "BeginGroup;"
    Intestazione = Intestazione & "TooltipText;"
    Intestazione = Intestazione & "FaceId;"
    Intestazione = Intestazione & "DaEsportazione;"
    Intestazione = Intestazione & "DaGestire;"
    Intestazione = Intestazione & "SoloInManutenzione;"
    Intestazione = Intestazione & "NascondiSeNonAbilitata;"
    Intestazione = Intestazione & "CreaPopupSeMancante;"
    Intestazione = Intestazione & "RibbonTab;"
    Intestazione = Intestazione & "RibbonGroup;"
    Intestazione = Intestazione & "RibbonControlId;"
    Intestazione = Intestazione & "RibbonLabel;"
    Intestazione = Intestazione & "RibbonOnAction;"
    Intestazione = Intestazione & "Note"

    Print #f, Intestazione

    Call EsportaControlliMenuLegacyCSV( _
            cb.Controls, _
            f, _
            nomeBarra, _
            0, _
            nomeBarra, _
            "", _
            "", _
            Format(Now, "yyyy-mm-dd hh:nn:ss"))

    Close #f

    MsgBox "Esportazione struttura menu completata." & vbCrLf & _
           percorsoFile, vbInformation

    Exit Sub

GestioneErrore:
    On Error Resume Next
    If f <> 0 Then Close #f

    MsgBox "Errore durante l'esportazione del menu legacy in CSV:" & vbCrLf & _
           Err.Number & " - " & Err.Description, vbExclamation

End Sub


Private Sub EsportaControlliMenuLegacyCSV( _
    ByVal controlli As Object, _
    ByVal numeroFile As Integer, _
    ByVal nomeBarra As String, _
    ByVal Livello As Long, _
    ByVal percorsoPadre As String, _
    ByVal percorsoPopupPadre As String, _
    ByVal menuPrincipaleCorrente As String, _
    ByVal dataEsportazione As String)

    On Error Resume Next

    Dim ctl As Object
    Dim TipoControlloCodice As Long
    Dim tipoControllo As String
    Dim Caption As String
    Dim captionPulita As String
    Dim percorsoCompleto As String
    Dim percorsoPopup As String
    Dim menuPrincipale As String
    Dim onAction As String
    Dim nomeFunzione As String
    Dim argomentiFunzione As String
    Dim tagVoce As String
    Dim riga As String

    For Each ctl In controlli

        TipoControlloCodice = SafeType(ctl)
        tipoControllo = NomeTipoControlloMenu(TipoControlloCodice)

        Caption = SafeCaption(ctl)
        captionPulita = NormalizzaCaptionMenu(Caption)

        If Len(Trim$(captionPulita)) = 0 Then
            captionPulita = "(senza caption)"
        End If

        percorsoCompleto = percorsoPadre & " > " & captionPulita

        If Livello = 0 Then
            menuPrincipale = captionPulita
        Else
            menuPrincipale = menuPrincipaleCorrente
        End If

        If TipoControlloCodice = msoControlPopup Then

            If Len(Trim$(percorsoPopupPadre)) = 0 Then
                percorsoPopup = captionPulita
            Else
                percorsoPopup = percorsoPopupPadre & "|" & captionPulita
            End If

        Else

            percorsoPopup = percorsoPopupPadre

        End If

        tagVoce = SafeTag(ctl)
        onAction = SafeOnAction(ctl)

        nomeFunzione = EstraiNomeFunzioneDaOnAction(onAction)
        argomentiFunzione = EstraiArgomentiDaOnAction(onAction)

        riga = ""
        riga = riga & CampoCsv(CreaIdMenu(nomeBarra, percorsoCompleto, TipoControlloCodice, SafeIndex(ctl))) & ";"
        riga = riga & CampoCsv(dataEsportazione) & ";"
        riga = riga & CampoCsv(nomeBarra) & ";"
        riga = riga & CampoCsv(CStr(Livello)) & ";"
        riga = riga & CampoCsv(CStr(SafeIndex(ctl))) & ";"
        riga = riga & CampoCsv(CStr(SafeId(ctl))) & ";"
        riga = riga & CampoCsv(tipoControllo) & ";"
        riga = riga & CampoCsv(CStr(TipoControlloCodice)) & ";"
        riga = riga & CampoCsv(Caption) & ";"
        riga = riga & CampoCsv(captionPulita) & ";"
        riga = riga & CampoCsv(menuPrincipale) & ";"
        riga = riga & CampoCsv(percorsoCompleto) & ";"
        riga = riga & CampoCsv(percorsoPopup) & ";"
        riga = riga & CampoCsv(tagVoce) & ";"
        riga = riga & CampoCsv(onAction) & ";"
        riga = riga & CampoCsv(nomeFunzione) & ";"
        riga = riga & CampoCsv(argomentiFunzione) & ";"
        riga = riga & CampoCsv(SiNoCSV(SafeVisible(ctl))) & ";"
        riga = riga & CampoCsv(SiNoCSV(SafeEnabled(ctl))) & ";"
        riga = riga & CampoCsv(SiNoCSV(SafeBeginGroup(ctl))) & ";"
        riga = riga & CampoCsv(SafeTooltipText(ctl)) & ";"
        riga = riga & CampoCsv(CStr(SafeFaceId(ctl))) & ";"

        ' Campi di governo futuro
        riga = riga & CampoCsv("-1") & ";"  ' DaEsportazione
        riga = riga & CampoCsv("0") & ";"   ' DaGestire
        riga = riga & CampoCsv("0") & ";"   ' SoloInManutenzione
        riga = riga & CampoCsv("0") & ";"   ' NascondiSeNonAbilitata
        riga = riga & CampoCsv("0") & ";"   ' CreaPopupSeMancante
        riga = riga & CampoCsv("NESSUNA") & ";"

        ' Campi preparatori per futura Ribbon
        riga = riga & CampoCsv("") & ";"
        riga = riga & CampoCsv("") & ";"
        riga = riga & CampoCsv("") & ";"
        riga = riga & CampoCsv(captionPulita) & ";"
        riga = riga & CampoCsv(onAction) & ";"
        riga = riga & CampoCsv("")

        Print #numeroFile, riga

        If TipoControlloCodice = msoControlPopup Then
            If Not SafeControls(ctl) Is Nothing Then
                Call EsportaControlliMenuLegacyCSV( _
                        SafeControls(ctl), _
                        numeroFile, _
                        nomeBarra, _
                        Livello + 1, _
                        percorsoCompleto, _
                        percorsoPopup, _
                        menuPrincipale, _
                        dataEsportazione)
            End If
        End If

    Next ctl

End Sub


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


Private Function EstraiNomeFunzioneDaOnAction(ByVal onAction As String) As String

    Dim s As String
    Dim p As Long

    s = Trim$(onAction)

    If Left$(s, 1) = "=" Then
        s = mID$(s, 2)
    End If

    p = InStr(1, s, "(", vbTextCompare)

    If p > 0 Then
        EstraiNomeFunzioneDaOnAction = Trim$(Left$(s, p - 1))
    Else
        EstraiNomeFunzioneDaOnAction = Trim$(s)
    End If

End Function


Private Function EstraiArgomentiDaOnAction(ByVal onAction As String) As String

    Dim s As String
    Dim p1 As Long
    Dim p2 As Long

    s = Trim$(onAction)

    p1 = InStr(1, s, "(", vbTextCompare)
    p2 = InStrRev(s, ")")

    If p1 > 0 And p2 > p1 Then
        EstraiArgomentiDaOnAction = mID$(s, p1 + 1, p2 - p1 - 1)
    Else
        EstraiArgomentiDaOnAction = ""
    End If

End Function


Private Function NormalizzaCaptionMenu(ByVal testo As String) As String

    testo = Replace(testo, "&", "")
    testo = Replace(testo, "...", "")
    testo = Trim$(testo)

    NormalizzaCaptionMenu = testo

End Function


Private Function CreaIdMenu( _
    ByVal nomeBarra As String, _
    ByVal percorsoCompleto As String, _
    ByVal tipoControllo As Long, _
    ByVal indice As Long) As String

    Dim s As String

    s = nomeBarra & "|" & percorsoCompleto & "|" & CStr(tipoControllo) & "|" & CStr(indice)

    s = Replace(s, "&", "")
    s = Replace(s, ">", "_")
    s = Replace(s, "|", "_")
    s = Replace(s, " ", "_")
    s = Replace(s, "/", "_")
    s = Replace(s, "\", "_")
    s = Replace(s, "'", "")
    s = Replace(s, """", "")
    s = Replace(s, "(", "")
    s = Replace(s, ")", "")
    s = Replace(s, ".", "")
    s = Replace(s, "-", "_")

    Do While InStr(s, "__") > 0
        s = Replace(s, "__", "_")
    Loop

    CreaIdMenu = Left$(s, 200)

End Function


Private Function CampoCsv(ByVal valore As String) As String

    valore = Nz(valore, "")
    valore = Replace(valore, """", """""")
    CampoCsv = """" & valore & """"

End Function
Private Function SiNoCSV(ByVal valore As Boolean) As String

    If valore Then
        SiNoCSV = "-1"
    Else
        SiNoCSV = "0"
    End If

End Function

Private Function PulisciNomeFile(ByVal testo As String) As String

    Dim s As String

    s = testo
    s = Replace(s, "\", "_")
    s = Replace(s, "/", "_")
    s = Replace(s, ":", "_")
    s = Replace(s, "*", "_")
    s = Replace(s, "?", "_")
    s = Replace(s, """", "_")
    s = Replace(s, "<", "_")
    s = Replace(s, ">", "_")
    s = Replace(s, "|", "_")
    s = Replace(s, " ", "_")

    PulisciNomeFile = s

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

    If SafeType(ctl) = msoControlButton Then
        SafeOnAction = ctl.onAction
    Else
        SafeOnAction = ""
    End If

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

    If SafeType(ctl) = msoControlButton Then
        SafeFaceId = ctl.faceId
    Else
        SafeFaceId = 0
    End If

End Function

Private Function SafeControls(ByVal ctl As Object) As Object
    On Error Resume Next

    If SafeType(ctl) = msoControlPopup Then
        Set SafeControls = ctl.Controls
    Else
        Set SafeControls = Nothing
    End If

End Function
