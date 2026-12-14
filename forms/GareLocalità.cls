Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

Private Sub DataI_AfterUpdate()
    Dim DataITemp
    DataITemp = Format(DataI.Value, "mm/dd/yy")
    DataI.DefaultValue = "#" & DataITemp & "#"
End Sub

Private Sub Form_BeforeUpdate(Cancel As Integer)
    If Sesso = "F" Then
        Sesso.DefaultValue = "M"
    Else
        Sesso.DefaultValue = "F"
    End If
    Turno.DefaultValue = Turno.Value
    GaraNum.DefaultValue = GaraNum + 1
    IdGara.DefaultValue = """" & IdGara.Value & """"
    Periodo.DefaultValue = """" & Periodo.Value & """"
End Sub

Private Sub Sesso_Enter()
    Sesso.Requery
    If Sesso.DefaultValue <> "" Then
        Sesso = Sesso.DefaultValue
    End If
End Sub
