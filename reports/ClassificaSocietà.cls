Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database   'Utilizza il tipo di ordinamento del database per i confronti fra stringhe
Option Explicit
Dim Descreport As String
Dim Internazionale As Integer
Dim SenzaStaffette As Integer
Dim TipoCampionato As Integer

Private Sub Detail1_Format(Cancel As Integer, FormatCount As Integer)
    If Me.Base > 0 Then
        Me.Note.Visible = True
    Else
        Me.Note.Visible = False
    End If
End Sub
Private Sub IntestazionePagina_Format(Cancel As Integer, FormatCount As Integer)
    Dim db As Object
    Dim QdfGare As Object
    Dim rcsGare As Object
    Dim Titolotxt As String

    If Forms!inizio!Comitato = "Uisp" Then
        If Forms!LocalitàDati!PunteggioFasce = 0 Or Me.OpenArgs = "performance" Or Me.OpenArgs = "agonisti" Then 'If TipoCampionato > 1 Or Me.OpenArgs = "performance" Or Me.OpenArgs = "agonisti" Then
            Me.Section("IdFascia").Visible = False
        Else
            Me.Section("IdFascia").Visible = True
        End If
    Else
        If Forms!LocalitàDati!PunteggioFasce = 0 Or Me.OpenArgs = "performance" Or Me.OpenArgs = "agonisti" Then
            Me.Section("IdFascia").Visible = False
        Else
            Me.Section("IdFascia").Visible = True
        End If
    End If
    Select Case TipoStampa
        Case 1
            If Internazionale Then
                Titolotxt = "Team Rankings after event " & DLookup("GaraTxtEng", "QryUltimaGaraTxt")
            Else
                Titolotxt = "Classifica Società " & Descreport & " dopo la gara " & DLookup("GaraTxt", "QryUltimaGaraTxt")
            End If
        Case 2
            If Internazionale Then
                Titolotxt = "Team Rankings end turn # " & Forms!ImpostaLocalitàMeeting!TurnoClSocietà
            Else
                Titolotxt = "Classifica Società " & Descreport & " al termine del turno n." & Forms!ImpostaLocalitàMeeting!TurnoClSocietà
            End If
        Case 3
            If Internazionale Then
                Titolotxt = "TEAM RANKINGS"
            Else
                Titolotxt = "CLASSIFICA SOCIETA' " & Descreport
            End If
        Case 4
            Titolotxt = "CLASSIFICA SOCIETA' PERFORMANCE"
        Case 5
            Titolotxt = "CLASSIFICA SOCIETA' PERFORMANCE Stagionale"
    End Select
    If SenzaStaffette = 1 And TipoStampa <> 5 Then
        Titolotxt = Titolotxt & " - SENZA STAFFETTE - "
    End If
    Me!Titolo = Titolotxt
End Sub

Private Sub Report_Open(Cancel As Integer)
    If SysCmd(acSysCmdGetObjectState, acForm, "LocalitàDati") = acObjStateOpen Then
        Internazionale = Forms!LocalitàDati!Internazionale
        TipoCampionato = Forms!LocalitàDati!TipoCampionato
    Else
        Internazionale = False
        TipoCampionato = 99
    End If
    If SysCmd(acSysCmdGetObjectState, acForm, "ImpostaLocalitàMeeting") = acObjStateOpen Then
        SenzaStaffette = Forms!ImpostaLocalitàMeeting!SenzaStaffette
    Else
        SenzaStaffette = 1
    End If
    If Internazionale Then
        Me.LabelNro.ControlSource = "=''"
        Me.LabelSocieta.ControlSource = "='Team'"
        Me.labelRegione.ControlSource = "='Reg./Country'"
        Me.LabelPunti.ControlSource = "='Points'"
        Me.LabelOro.ControlSource = "='Oro'"
        Me.LabelArgento.ControlSource = "='Arg'"
        Me.LabelBronzo.ControlSource = "='Bro'"
    Else
        Me.LabelNro.ControlSource = "='Ord'"
        Me.LabelSocieta.ControlSource = "='Società'"
        Me.labelRegione.ControlSource = "='Reg.'"
        Me.LabelPunti.ControlSource = "='Punti'"
        Me.LabelOro.ControlSource = "='Oro'"
        Me.LabelArgento.ControlSource = "='Arg'"
        Me.LabelBronzo.ControlSource = "='Bro'"
    End If
    Descreport = Forms!inizio!TipoPunteggio
End Sub
