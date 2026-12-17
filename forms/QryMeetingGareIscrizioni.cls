Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database
Option Explicit
Private Sub Anteprima_AfterUpdate()
    Forms!inizio!AnteprimaCartellino = Me.Anteprima
    Me.StampaCartellino.SetFocus
End Sub

Private Sub Form_Activate()
    Me.Anteprima = Forms!inizio!AnteprimaCartellino
    DoCmd.GoToRecord acActiveDataObject, , acNewRec
    IdGaraLocalità.SetFocus
End Sub

Private Sub Form_AfterUpdate()
    DoCmd.SetWarnings False
    DoCmd.OpenQuery "cmdAggPrimatoCatS"
    Call aggRecordIscrizioneM(Forms!MeetingIscrizioni.CodiceAtleta, Me.IdGara)
End Sub

Private Sub Form_BeforeUpdate(Cancel As Integer)
On Error GoTo err_Form_BeforeUpdate
    If Not IsNull(IdGaraLocalità) Then
        CodiceAtleta = Forms!MeetingIscrizioni!CodiceAtleta
        IdLocalità = Forms!ImpostaLocalitàMeeting!CercaLocalità
        Me!TempoIscrizione = Format([Min], "00") & "." & Format([Sec], "00") & "." & Format([Cent], "00")
        If Me.NewRecord Then
            Me!ProgressivoGare = DLookup("UltimaReg", "qryUltimaRegGara") + 1 'Me!ProgressivoGare + 1
            Registrazione = Me!ProgressivoGare
        Else
            Me!OrdineTempoIscrizione = 0
        End If
    End If
exit_Form_BeforeUpdate:
    Exit Sub
err_Form_BeforeUpdate:
    GestisciErrore "Form_BeforeUpdate"   ' revisione: messaggio + registro + ripristino avvisi (era: MsgBox Error$)
    Resume exit_Form_BeforeUpdate
End Sub
Private Sub Form_Close()
    Forms!MeetingIscrizioni!AtletatXT.SetFocus
End Sub
Private Sub Min_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyTab Or KeyAscii = vbKeyReturn Then
        'Application.Echo False
        If IsNull(IdGaraLocalità) Or IdGaraLocalità = 0 Then
            DoCmd.Close acDefault
        End If
        'Application.Echo True
    End If
End Sub

Private Sub ModuloFin_AfterUpdate()
    Me.StampaCartellino.SetFocus
End Sub

Private Sub StampaCartellino_Click()
    Dim DocName As String
    Dim LinkCriteria As String
    Dim FinestraDialogo As Integer
    Dim Messaggio As String
    Dim risposta As Integer
    If Not Me.ModuloFin Then
        DocName = "StampaCartellini_fincatura" '"StampaCartelliniDaScheda"
    Else
        DocName = "StampaCartelliniFin" '"StampaCartelliniDaScheda"
    End If
    Forms!ImpostaLocalitàMeeting!StCartellinoPartenza = Null
    Forms!ImpostaLocalitàMeeting!StCartellinoFine = Null
    Forms!ImpostaLocalitàMeeting!TipoStampaCartellini = 0
    'Forms!ImpostaLocalitàMeeting!SelezioneGara = 0
    Forms!ImpostaLocalitàMeeting!Registrazione = Registrazione
    Const MB_OK = 0, MB_OKCANCEL = 1            ' Definisce i pulsanti.
    Const MB_YesNoCancel = 3, MB_YESNO = 4
    Const MB_ICONSTOP = 16, MB_ICONQUESTION = 32        ' Definisce le icone.
    Const MB_ICONEXCLAMATION = 48, MB_ICONINFORMATION = 64
    Const MB_DEFBUTTON2 = 256, IDYES = 6, IDNO = 7, IDCANC = 2 ' Definisce altre costanti.
    FinestraDialogo = MB_OKCANCEL + MB_ICONEXCLAMATION
    Messaggio = "Alloggiare i cartellini nel caricatore, quando pronti premere Invio"
    DoCmd.SetWarnings False
    If Me.Anteprima Then
        Me.Modal = False
        DoCmd.OpenReport DocName, acViewPreview
    Else
        Beep
        risposta = MsgBox(Messaggio, FinestraDialogo, "Avviso di Stampa")
        DoCmd.OpenReport DocName, acViewNormal
    End If
    IdGaraLocalità.SetFocus
    DoCmd.SetWarnings True
End Sub
