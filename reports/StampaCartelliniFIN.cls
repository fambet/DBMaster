Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

Private Sub Report_Close()
    If SysCmd(acSysCmdGetObjectState, acForm, "QryMeetingGareIscrizioni") = acObjStateOpen Then
        DoCmd.OpenForm "QryMeetingGareIscrizioni"
    End If
End Sub
