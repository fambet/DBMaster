Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database
Option Explicit   ' obbligo di dichiarare le variabili (revisione fase 2, 16/12/2026)

Private Sub Form_Activate()
    ' rev. 01/01/2027: atleta e gara arrivano da modPassaggi, cosi' la maschera si
    ' apre sia dalla scheda sia dalla batteria.
    Me.DescGaraTxt = PassaggiDescGaraInUso()
    Me.AtletaTxt = PassaggiNomeInUso()
    DoCmd.GoToRecord acActiveDataObject, , acNewRec
    Me.Distanza.SetFocus
End Sub

Private Sub Form_AfterUpdate()
    DoCmd.SetWarnings False
    DoCmd.OpenQuery "cmdAggUltimoPassaggio_Atleta"
    If Me.Passaggio = 1 Then
        DoCmd.OpenQuery "cmdAggTempoPassaggio_Parziale1_Atleta"
    Else
        DoCmd.OpenQuery "cmdAggTempoPassaggio_Parziale_Atleta"
    End If
End Sub

Private Sub Form_BeforeUpdate(Cancel As Integer)
    If Not IsNull(Me.Distanza) And Me.Distanza <> "" Then
        ' Codice interrotto da un errore: non si sa piu' di chi sono i passaggi.
        If PassaggiGaraInUso() = 0 Then
            MsgBox "Chiudere e riaprire i passaggi: il passaggio non e' stato salvato.", vbExclamation, "Passaggi"
            Cancel = True
            Exit Sub
        End If
        Me.IdGaraLocalità = PassaggiGaraInUso()
        Me.Registrazione = PassaggiRegistrazioneInUso()
        Me.CodiceAtleta = PassaggiAtletaInUso()
        If Me.Ore > 0 Then
            Me!Tempo = Format([Ore], "0") & "." & Format([Min], "00") & "." & Format([Sec], "00") & "." & Format([Cent], "00")
        Else
            Me!Tempo = Format([Min], "00") & "." & Format([Sec], "00") & "." & Format([Cent], "00")
        End If
        If IsNull(Me!PassaggioPost) Or Me!PassaggioPost = 0 Then
            Me!PassaggioPost = Me.Passaggio + 1
        End If
    End If
End Sub

Private Sub Form_Close()
On Error GoTo Error_Form_Close
    TornaDaPassaggi                       ' maschera che ha aperto i passaggi (modPassaggi)
Exit_Form_Close:
    DoCmd.SetWarnings True
    Exit Sub
Error_Form_Close:
    GestisciErrore "Form_Close"   ' revisione: messaggio + registro + ripristino avvisi (era: MsgBox Err.Description)
    Resume Exit_Form_Close
End Sub

Private Sub Form_Error(DataErr As Integer, Response As Integer)
    Me.Undo
End Sub

Private Sub Min_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyTab Or KeyAscii = vbKeyReturn Then
        If IsNull(Me.Distanza) Or Me.Distanza = 0 Then
            DoCmd.Close acDefault
        End If
    End If
End Sub

Private Sub Ore_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyTab Or KeyAscii = vbKeyReturn Then
        If IsNull(Me.Distanza) Or Me.Distanza = 0 Then
            DoCmd.Close acDefault
        End If
    End If
End Sub
