Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database   'Utilizza il tipo di ordinamento del database per i confronti fra stringhe
Option Explicit   ' obbligo di dichiarare le variabili (revisione fase 2, 16/12/2026)
Dim DescPeriodo As String
Private Sub Detail1_Format(Cancel As Integer, FormatCount As Integer)
    If Forms!ImpostaLocalitàMeeting!ClassificaVeterani And Me.Veterano Then
        Me.Atleta.FontWeight = 700
    Else
        Me.Atleta.FontWeight = 400
    End If
    If Me.AtletiStaffetta = "" Then
    End If
End Sub
Private Sub IntestazioneGruppo4_Format(Cancel As Integer, FormatCount As Integer)
    If Me.Staffetta Then
        Me.ColonnaCodiceAtleta.Visible = False
        Me.Atleta.Visible = False
        Me.Sesso.Visible = False
        Me.Società.Visible = False
        Me.AnnoNascita.Visible = False
        Me.DescCategoria2.Visible = False
        Me.DescCategoriaStaffetta.Visible = True
        Me.AtletaStaffetta.Visible = True
        Me.AtletiStaffetta.Visible = True
    Else
        Me.ColonnaCodiceAtleta.Visible = True
        Me.Atleta.Visible = True
        Me.Sesso.Visible = True
        Me.Società.Visible = True
        Me.AnnoNascita.Visible = True
        Me.DescCategoria2.Visible = True
        Me.DescCategoriaStaffetta.Visible = False
        Me.AtletaStaffetta.Visible = False
        Me.AtletiStaffetta.Visible = True
    End If
    If Forms!ProgrammaGareMeeting!ColonnaCorsia = -1 Then
        Me.Section("PièDiPaginaGruppo2").Visible = True
        'Me.OrdineTempoIscrizione.Visible = False
        'Me.OrdineGara.Visible = False
        'Me.Corsia.Visible = True
        'Me.Ordine.ControlSource = Me.Corsia
    Else
        Me.Section("PièDiPaginaGruppo2").Visible = False
        'Me.OrdineTempoIscrizione.Visible = True
        'Me.OrdineGara.Visible = True
        'Me.Corsia.Visible = False
        'Me.Ordine.ControlSource = Me.OrdineTempoIscrizione
    End If
End Sub

Private Sub PièDiPaginaGruppo1_Format(Cancel As Integer, FormatCount As Integer)
    Me.Page = 0
End Sub
Private Sub Report_Open(Cancel As Integer)

On Error GoTo Err_Report_Open

    ' Revisione 16/12/2026: i loghi avevano il percorso fisso C:\Master\...;
    ' ora vengono presi da Immagini\<comitato>\ nella cartella del programma.
    ImpostaLoghiReport Me

    Me.Section("IntestazioneGruppo0").Visible = False
    'If [Forms]![ProgrammaGareMeeting]![TipoStampa] < 3 Then
        If Forms!ProgrammaGareMeeting!Copertina = 2 Then
            Section("IntestazioneGruppo1").Visible = False
        ElseIf Forms!ProgrammaGareMeeting!Riepilogo = 2 Then
            InterruzionePaginaElencoSocieta.Visible = False
            'SaltoPaginaStatistica.Visible = False
            SocietàIscritte.Visible = False
        End If
    'Else
        'Section("IntestazioneGruppo1").Visible = False
    'End If

    If Forms!LocalitàDati!Internazionale Then
        Me.LabelProgrammaGare.ControlSource = "='START LIST'"
        Me.Nazione.Visible = True
    Else
        Me.LabelProgrammaGare.ControlSource = "='PROGRAMMA GARE'"
        Me.Nazione.ControlSource = "=Regione"
        Me.Nazione.Visible = True
    End If
    Select Case Forms!LocalitàDati!ColonnaCodiceAtleta
        Case 1
            Me.ColonnaCodiceAtleta.ControlSource = "CodiceAtletaProgramma"
        Case 2
            Me.ColonnaCodiceAtleta.ControlSource = "Regione"
        Case 3
            Me.ColonnaCodiceAtleta.ControlSource = "=''"
    End Select
    If Forms!inizio!Comitato <> "Uisp" Then
        Me.PièPaginaPagina2.Visible = False
    End If
    If Forms!ProgrammaGareMeeting!ColonnaCorsia = -1 Then
        Me.GroupLevel(2).KeepTogether = 1
    Else
        Me.GroupLevel(2).KeepTogether = 2
    End If
Exit_Report_Open:
    Exit Sub
Err_Report_Open:
    DoCmd.Echo True
    DoCmd.SetWarnings True
    MsgBox Error$
    Resume Exit_Report_Open
End Sub
