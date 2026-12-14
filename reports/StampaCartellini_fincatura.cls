Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

Private Sub Detail1_Format(Cancel As Integer, FormatCount As Integer)
    If Forms!Parametri!Command = "Fin" Then
        Federazione = "F.I.N" & vbCrLf & "Com.Reg.le"
    Else
        Federazione = "UISP" & vbCrLf & "Lega Nuoto:"
    End If
End Sub

Private Sub Report_Close()
    If SysCmd(acSysCmdGetObjectState, acForm, "QryMeetingGareIscrizioni") = acObjStateOpen Then
        DoCmd.OpenForm "QryMeetingGareIscrizioni"
    End If
End Sub

Private Sub Report_Open(Cancel As Integer)
    'If Caricata("StampaCartellini") Then
        'If Forms!StampaCartellini!TipoStampa = 2 Then
            'Me.GroupLevel(0).ControlSource = "RecordCartellino"
        'End If
        'If Forms!StampaCartellini!GruppoCategoria = 2 Then
            'Me.GroupLevel(1).ControlSource = "= 0 + 0"
        'End If
    'End If
    If PercorsoDatabase Like "*Fin*" Then
        CodiceAtleta.Visible = True
        CodSocietà.Visible = True
    End If
End Sub
