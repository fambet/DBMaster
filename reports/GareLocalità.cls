Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

Private Sub Report_Open(Cancel As Integer)
    If Forms!LocalitàDati!Internazionale Then
        On Error Resume Next
        Me.GaraTxt.ControlSource = "=GaraTxtEng"
    End If
End Sub
