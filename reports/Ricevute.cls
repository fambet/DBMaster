Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database   'Utilizza il tipo di ordinamento del database per i confronti fra stringhe
Option Explicit   ' obbligo di dichiarare le variabili (revisione fase 2, 16/12/2026)
Dim TotVersato As Single

Private Sub IntestazioneGruppo0_Format(Cancel As Integer, FormatCount As Integer)
    Me.IntestazioneRicevuta = Forms!ImpostaLocalitàMeeting!Organizzazione.Column(2)
    '="LEGA NUOTO TOSCANA - COMITATO REGIONALE TOSCANO U.I.S.P. - Via Bocchi, 32 - 50126 Firenze - C.F. 94071350485"
End Sub

Private Sub PièDiPaginaGruppo1_Format(Cancel As Integer, FormatCount As Integer)

    If IsNull(Forms!Ricevute!Note) Or Forms!Ricevute!Note = "" Then
        Me.Note = Forms!inizio!TestoFissoRicevuta
    Else
        Me.Note = Forms!Ricevute!Note
    End If
    Me.NumRicevuta = "RICEVUTA N. " & Me!progressivo & " DEL " & Me!DataManifestazione
End Sub
