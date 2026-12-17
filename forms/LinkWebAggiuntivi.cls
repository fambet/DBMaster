Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database
Option Explicit   ' obbligo di dichiarare le variabili (revisione fase 2, 16/12/2026)
Dim fb As OPENFILENAME

Private Sub Esci_Click()
On Error GoTo Err_Esci_Click
    DoCmd.Close
Exit_Esci_Click:
    Exit Sub
Err_Esci_Click:
    GestisciErrore "Esci_Click"   ' revisione: messaggio + registro + ripristino avvisi (era: MsgBox Err.Description)
    Resume Exit_Esci_Click
End Sub

Private Sub Form_AfterInsert()
    'Me!IdLocalità = Forms!LocalitàDati!IdLocalità
End Sub
Private Sub Form_Close()
    'DoCmd.GoToRecord , , acNext
    'DoCmd.RunCommand acCmdSaveRecord
    Call ChiudiMaschera(Me.OpenArgs, Me.Name)
End Sub

Private Sub LinkPath_AfterUpdate()
    Me!IdLocalità = Forms!LocalitàDati!IdLocalità
End Sub

Private Sub LinkPathTxt_Click()
On Error GoTo Err_LinkPathTxt_Click
    Dim risposta As Integer
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")   ' late binding (era: As New FileSystemObject)
    Dim FileName As String

    risposta = ShowFile(Me, fb, , "pdf")
    If risposta <> 0 Then
        FileName = Left(fb.lpstrFile, InStr(fb.lpstrFile, vbNullChar) - 1)
        Me.LinkPath = fso.GetFileName(FileName)
        Me.Percorso = fso.GetParentFolderName(FileName)
        Call LinkPath_AfterUpdate
    End If
exit_LinkPathTxt_Click:
    On Error Resume Next
    Exit Sub
Err_LinkPathTxt_Click:
    GestisciErrore "LinkPathTxt_Click"   ' revisione: messaggio + registro + ripristino avvisi (era: MsgBox Err.Description)
    Resume exit_LinkPathTxt_Click
End Sub

Private Sub PubblicaLinkAggiuntivi_Click()
On Error GoTo Err_PubblicaLinkAggiuntivi_Click
    Dim qdfLinkWebEsterni As Object
    Dim rcsLinkWebEsterni As Object

    Set qdfLinkWebEsterni = CurrentDb.QueryDefs("qryLinkWebAggiuntivi")
    qdfLinkWebEsterni.Parameters("[forms]![LocalitàDati]![IdLocalità]") = Forms!LocalitàDati!IdLocalità
    Set rcsLinkWebEsterni = qdfLinkWebEsterni.OpenRecordset
    Do Until rcsLinkWebEsterni.EOF
        Call UploadFTP(rcsLinkWebEsterni!Percorso & "\", rcsLinkWebEsterni!LinkPath, 1)
        rcsLinkWebEsterni.MoveNext
    Loop
    Forms!LocalitàDati!risultatiWeb = 1
    Call CreaIndiceGare

exit_PubblicaLinkAggiuntivi_Click:
    On Error Resume Next
    Set qdfLinkWebEsterni = Nothing
    Set rcsLinkWebEsterni = Nothing
    Exit Sub
Err_PubblicaLinkAggiuntivi_Click:
    GestisciErrore "PubblicaLinkAggiuntivi_Click"   ' revisione: messaggio + registro + ripristino avvisi (era: MsgBox Err.Description)
    Resume exit_PubblicaLinkAggiuntivi_Click
End Sub
