Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database
Option Explicit
Sub RegistraDllCompressione()
    Dim retCode As Long
    retCode = RegisterXZipDLL()
    If Err <> 0 Then
        ' probably the DLL isn't there
        MsgBox "IL FILE RELATIVO ALLA DLL PER LA COMPRESSIONE DEI DATI NON E STATO TROVATO"
    ElseIf retCode <> 0 Then
        ' the registration run but failed
        MsgBox "eRRORE DURANTE LA REGISTRAZIONE DELLA DLL PER LA COMPRESSIONE DEI DATI"
    End If
End Sub
Sub CopiaImmagini()
    Dim fs As Object
    Dim PathImmagini As String
    If Me.Comitato = "FIN" Then
        PathImmagini = "Immagini\FIN\*.*"
    Else
        PathImmagini = "Immagini\UISP\*.*"
    End If
    Set fs = CreateObject("Scripting.FileSystemObject")
    fs.CopyFile PercorsoDatabase & PathImmagini, PercorsoDatabase
End Sub

Private Sub Form_Activate()

    Dim numeroErrore As Long
    Dim descrizioneErrore As String

    On Error GoTo Err_Form_Activate

    If Now < DLookup("Scadenza", "qryScadenza") Then

        PercorsoDatabase = CurrentProject.path

        If Right$(PercorsoDatabase, 1) <> "\" Then
            PercorsoDatabase = PercorsoDatabase & "\"
        End If

        NomeDatabase = Dir(CurrentDb.Name)

        ChDrive PercorsoDatabase
        ChDir PercorsoDatabase

        ' Mantiene la visibilità del controllo
        ' Località della maschera Inizio.

        If SysCmd(acSysCmdGetObjectState, _
                  acForm, _
                  "ImpostaLocalitàMeeting") = acObjStateOpen Then

            Me!Località.Visible = True

        Else

            Me!Località.Visible = False

        End If

        ' Menu gestito da tabella (moduli comuni con DBMeeting, rev. 19/12/2026):
        ' stato delle voci (localita', manutenzione, regole del programma) e
        ' titolo "DBMaster - Manutenzione" quando la manutenzione e' attiva.
        Call DBMMenuAggiornaStato
        Call DBMMenuAggiornaInizio

    Else

        DoCmd.Quit

    End If

Exit_Form_Activate:
    DoCmd.Echo True
    Exit Sub

Err_Form_Activate:

    numeroErrore = Err.Number
    descrizioneErrore = Err.Description

    DoCmd.Echo True

    MsgBox "Errore in Form_Activate (Inizio): " & _
           numeroErrore & " - " & descrizioneErrore, _
           vbExclamation

    Resume Exit_Form_Activate

End Sub
Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
    ' CTRL + SHIFT + M - Attiva modalità manutenzione
    If (Shift = (acCtrlMask + acShiftMask)) And (KeyCode = vbKeyM) Then

        KeyCode = 0

        Dim pwd As String
        pwd = InputBox("Modalità manutenzione - inserisci chiave:", "Manutenzione")

        If pwd = ChiaveManutenzione() Then

            Call AttivaModalitaManutenzione

            Me.flagManutenzione = 1

            MsgBox "Modalità manutenzione ATTIVATA." & vbCrLf & _
                   "Bypass SHIFT abilitato." & vbCrLf & _
                   "Le funzioni tecniche sono ora disponibili.", vbInformation

        ElseIf Len(pwd) > 0 Then
            MsgBox "Chiave non valida.", vbExclamation
        End If

    ' CTRL + SHIFT + B - Disattiva modalità manutenzione
    ElseIf (Shift = (acCtrlMask + acShiftMask)) And (KeyCode = vbKeyB) Then

        KeyCode = 0

        Call DisattivaModalitaManutenzione

        Me.flagManutenzione = 0

        MsgBox "Modalità manutenzione DISATTIVATA." & vbCrLf & _
               "Bypass SHIFT disabilitato." & vbCrLf & _
               "Le funzioni tecniche non sono più disponibili all'utente finale.", vbInformation

    End If
End Sub


Private Sub Form_Load()

    On Error GoTo Err_Form_Load

    ' Inizializza la modalità manutenzione e
    ' aggiorna gli stati dei menu dalla tabella.

    Call InizializzaModalitaManutenzione

    If gManutenzioneAttiva Then
        Me.flagManutenzione = 1
    Else
        Me.flagManutenzione = 0
    End If

Exit_Form_Load:
    Exit Sub

Err_Form_Load:

    MsgBox "Errore in Form_Load:" & vbCrLf & _
           Err.Number & " - " & Err.Description, _
           vbExclamation

    Resume Exit_Form_Load

End Sub

Private Sub Form_Open(Cancel As Integer)
On Error GoTo Err_Form_Open
    Dim posizione As Integer
    Dim FileAggiornamento As String
    Dim rcsTabelle As Object
    Set rcsTabelle = CreateObject("ADODB.Recordset")   ' late binding (era: As New ADODB.Recordset)
    Dim NomeFileDati As String
    Dim NomeFileStorico As String
    Dim PercorsoFileDati As String
    Dim PercorsoFileStoria As String
    Dim risposta As Integer
    Dim fs As Object
    Dim strShortcut As String
    Dim NomeFileShortcut As String
    Dim PercorsoSalvataggio As String

    Set fs = CreateObject("Scripting.FileSystemObject")
    If Command() <> "" Then
        Me.Comitato = Command()
    Else
        Me.Comitato = "FIN"
    End If
    PercorsoDatabase = CurrentProject.path
    If Right(PercorsoDatabase, 1) <> "\" Then
        PercorsoDatabase = PercorsoDatabase & "\"
    End If
    ChDrive (PercorsoDatabase)
    ChDir (PercorsoDatabase)
    NomeDatabase = Dir(CurrentDb.Name)
    If Not fs.FolderExists(PercorsoDatabase & "AppoggioFile") Then
        fs.CreateFolder (PercorsoDatabase & "AppoggioFile")
    End If

    strShortcut = """" & PercorsoApp() & """ """ & CurrentDb.Name & """ /cmd FIN"
    PercorsoSalvataggio = PercorsoDatabase & "AppoggioFile\"
    NomeFileShortcut = PercorsoSalvataggio & "LinkPerDesktop.txt"
    Open NomeFileShortcut For Output As #1
    Print #1, strShortcut
    Close #1

    DoCmd.OpenForm "Parametri", acNormal, , , , acHidden
    If Not VerificaCollegamenti() Then
        Cancel = True
        DoCmd.Close acForm, "Parametri", acSaveNo
        GoTo Exit_Form_Open
    End If
    If Nz(Forms!Parametri!percorsoRete, "") = "" Then Call CopiaImmagini
    DoCmd.Close acForm, "Parametri"
    DoCmd.Close acForm, "MeetingIscritti"
    DoCmd.OpenForm "MeetingIscritti", , , , , acHidden
    CurrentDb.Execute "UPDATE Parametri, ParametriLoc SET Parametri.Regione = [ParametriLoc]![Regione]"
    DoCmd.OpenForm "Parametri", acNormal, , , , acHidden
    Me.Stagione = DLookup("Stagione", "Stagione")
    Me.TestoFissoRicevuta = DLookup("TestoFissoRicevuta", "Configurazioni")
    CodiceFittizio = DLookup("CodiceFittizio", "DimCodici")
    On Error Resume Next
    ' Revisione 16/12/2026: percorso del logo da PercorsoLogo (modPercorsi)
    If PercorsoLogo(Nz(Forms!Parametri!LogoInizio, ""), Me.Comitato) <> "" Then
        Logo.Picture = PercorsoLogo(Nz(Forms!Parametri!LogoInizio, ""), Me.Comitato)
    Else
        Logo.Picture = ""
    End If
    On Error GoTo Err_Form_Open

    Select Case Me.Comitato
        Case "FIN"
            LogoScritto.Caption = "F.I.N." & vbCrLf & "COMITATO" & vbCrLf & "REGIONALE"
        Case "UISP"
            LogoScritto.Caption = "U.I.S.P." & vbCrLf & "S.D.A. NUOTO" & vbCrLf & "REGIONALE"
    End Select
    'If Not fs.FileExists(Environ("windir") & "\Xzip.dll") Then
        'fs.CopyFile PercorsoDatabase & "Xzip.dll", Environ("windir") & "\"
        'Call RegistraDllCompressione
    'End If
    DoCmd.SetWarnings False
    DoCmd.OpenQuery "cmdAggTipoAtletaIncongruente"
    DoCmd.SetWarnings True

Exit_Form_Open:
    On Error Resume Next
    Set fs = Nothing
    DoCmd.Echo True
    Exit Sub
Err_Form_Open:
    Cancel = True
    RegistraEvento "Inizio.Form_Open", "Errore " & Err.Number & ": " & Err.Description   ' rev. 18/12/2026
    MsgBox Err.Description
    Resume Exit_Form_Open
End Sub
