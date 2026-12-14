Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database

Private Sub Comando2_Click()
On Error GoTo Err_Comando2_Click


    DoCmd.DoMenuItem acFormBar, acEditMenu, 8, , acMenuVer70
    DoCmd.DoMenuItem acFormBar, acEditMenu, 6, , acMenuVer70

Exit_Comando2_Click:
    Exit Sub

Err_Comando2_Click:
    MsgBox Err.Description
    Resume Exit_Comando2_Click

End Sub
