Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database   'Utilizza il tipo di ordinamento del database per i confronti fra stringhe
Option Explicit
Private Sub IntestazioneReport3_Format(Cancel As Integer, FormatCount As Integer)
    If Me.OpenArgs = "performance" Then 'Or Me.OpenArgs = "agonisti" Then
        Dim db As Object
        Dim QdfStorico As Object
        Dim RcsStorico As Object
        Dim UltimaData
        Dim UltimaManifestazione As String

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
        Me.Section("IdFascia").Visible = False
        If Me.OpenArgs = "performance" Then
            Me!Titolo = "CLASSIFICA SOCIETA' PERFORMANCE Stagionale  -  " & Format(Me!DescCampionato, ">")
        Else
            Me!Titolo = "CLASSIFICA SOCIETA' AGONISTI"
        End If
        Me.Titolo2 = "Aggiornamento alla manifestazione di " & UltimaManifestazione & " - " & UltimaData
    ElseIf Me.OpenArgs = "speed" Then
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
        Me.Section("IdFascia").Visible = False
        Me!Titolo = "CLASSIFICA SOCIETA' SPEED MASTER'  -  " & Format(Me!DescCampionato, ">")
        Me.Titolo2 = "Aggiornamento alla manifestazione di " & UltimaManifestazione & " - " & UltimaData
    Else
        Me.Section("IdFascia").Visible = True
        If Forms!ClassificaStagionale!ClassificaFinale Then
            Me!Titolo = "CLASSIFICA FINALE SOCIETA'  -  " & Format(Me!DescCampionato, ">")
            Me!Titolo2 = ""
        Else
            Me!Titolo = "CLASSIFICA PROVVISORIA SOCIETA'  -  " & Format(Me!DescCampionato, ">")
            Me.Titolo2 = "Aggiornamento alla manifestazione di " & Forms!ClassificaStagionale!UltimaManifestazione & " - " & Forms!ClassificaStagionale!UltimaData
        End If
    End If
End Sub

Private Sub Report_Open(Cancel As Integer)
    If Me.OpenArgs = "performance" Then
        Me.LabelMedia1.Visible = True
        Me.LabelMedia2.Visible = True
        Me.Media.Visible = True
        Me.LabelNumGare1.Visible = True
        Me.LabelNumGare2.Visible = True
        Me.NumGare.Visible = True
        Me.LabelAtleti1.Visible = False
        Me.LabelAtleti2.Visible = False
        Me.NumAtleti.Visible = False
        Me.LabelSoloGare1.Visible = False
        Me.LabelSoloGare2.Visible = False
        Me.PunteggioGare.Visible = False
    ElseIf Me.OpenArgs = "SPEED" Then
        Me.LabelMedia1.Visible = False
        Me.LabelMedia2.Visible = False
        Me.Media.Visible = False
        Me.LabelNumGare1.Visible = False
        Me.LabelNumGare2.Visible = False
        Me.NumGare.Visible = False
        Me.LabelAtleti1.Visible = True
        Me.LabelAtleti2.Visible = True
        Me.NumAtleti.Visible = True
        Me.LabelSoloGare1.Visible = False
        Me.LabelSoloGare2.Visible = False
        Me.PunteggioGare.Visible = False
    Else
        Me.LabelMedia1.Visible = False
        Me.LabelMedia2.Visible = False
        Me.Media.Visible = False
        Me.LabelNumGare1.Visible = False
        Me.LabelNumGare2.Visible = False
        Me.NumGare.Visible = False
        Me.LabelAtleti1.Visible = True
        Me.LabelAtleti2.Visible = True
        Me.NumAtleti.Visible = True
        Me.LabelSoloGare1.Visible = True
        Me.LabelSoloGare2.Visible = True
        Me.PunteggioGare.Visible = True
    End If
End Sub
