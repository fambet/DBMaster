Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database   'Utilizza il tipo di ordinamento del database per i confronti fra stringhe
Option Explicit   ' obbligo di dichiarare le variabili (revisione fase 2, 16/12/2026)

Private Sub IntestazioneReport3_Format(Cancel As Integer, FormatCount As Integer)
    If Me.OpenArgs = "speed" Or Me.OpenArgs = "top" Then
        Dim db As Object
        Dim QdfStorico As Object
        Dim RcsStorico As Object
        Dim UltimaData
        Dim UltimaManifestazione As String
        Dim parametro As String

        parametro = Me.OpenArgs
        Set db = CurrentDb()
        Set QdfStorico = db.QueryDefs("QryUltimaGaraStagione")
        Set RcsStorico = QdfStorico.OpenRecordset()
        If Not RcsStorico.EOF Then
            UltimaData = RcsStorico!DataGara
            UltimaManifestazione = RcsStorico!Località
        Else
            UltimaData = Null
        End If
        RcsStorico.Close
        Me.Titolo2 = "Aggiornamento alla manifestazione di " & UltimaManifestazione & " - " & UltimaData
        If parametro = "speed" Then
            Me!Titolo1 = "CLASSIFICA INDIVIDUALE MASTER SPEED"
        ElseIf parametro = "top" Then
            Me!Titolo1 = "CLASSIFICA INDIVIDUALE MASTER TOP"
        End If
    Else
        Me.Titolo1 = "CLASSIFICA INDIVIDUALE - " & Forms!ClassificheStagionali!TipoCampionato.Column(1)
        Me.Titolo2 = "Aggiornamento alla manifestazione di " & Forms!ClassificheStagionali!UltimaManifestazione & " - " & Forms!ClassificheStagionali!UltimaData
    End If
End Sub
