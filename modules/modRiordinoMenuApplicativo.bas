Attribute VB_Name = "modRiordinoMenuApplicativo"
Option Compare Database
Option Explicit

Private Const DB_OPEN_SNAPSHOT As Long = 4
Private Const DB_FAIL_ON_ERROR As Long = 128

' Sposta una voce di una posizione tra fratelli, senza agire subito sulla CommandBar.
Public Function SpostaVoceMenu(ByVal idVoce As Long, ByVal direzione As Long) As Boolean
    On Error GoTo EH
    Dim db As Object, ws As Object, rs As Object, fratello As Object
    Dim padre As Long, Ordine As Long, idVicino As Long, ordineVicino As Long
    Dim confronto As String, orientamento As String, stato As String
    Dim n As Long, d As String, inTrans As Boolean
    If direzione <> -1 And direzione <> 1 Then Err.Raise vbObjectError + 9401, , "Direzione non valida."
    Set db = CurrentDb
    Set rs = db.OpenRecordset("SELECT * FROM TabMenuLegacyConfig WHERE ID=" & idVoce, DB_OPEN_SNAPSHOT)
    If rs.EOF Then Err.Raise vbObjectError + 9402, , "Voce inesistente."
    If IsNull(rs!IdPadre) Then Err.Raise vbObjectError + 9403, , "Lo spostamento dei menu principali non e' ancora consentito."
    stato = UCase$(Trim$(Nz(rs!StatoVoce, "")))
    If stato = "NUOVA" Or stato = "DISMESSA" Then Err.Raise vbObjectError + 9404, , "Usare una voce attiva."
    padre = CLng(rs!IdPadre)
    Ordine = CLng(Nz(rs!OrdineVisualizzazione, 0))
    rs.Close: Set rs = Nothing

    confronto = IIf(direzione = -1, "<", ">")
    orientamento = IIf(direzione = -1, " DESC", " ASC")
    Set fratello = db.OpenRecordset( _
        "SELECT TOP 1 ID, OrdineVisualizzazione FROM TabMenuLegacyConfig " & _
        "WHERE IDPadre=" & padre & " AND ID<>" & idVoce & _
        " AND OrdineVisualizzazione " & confronto & Ordine & _
        " AND (StatoVoce Is Null OR StatoVoce NOT IN ('DISMESSA','NUOVA')) " & _
        "ORDER BY OrdineVisualizzazione" & orientamento & ", ID", DB_OPEN_SNAPSHOT)
    If fratello.EOF Then
        fratello.Close
        SpostaVoceMenu = False
        Exit Function
    End If
    idVicino = CLng(fratello!Id)
    ordineVicino = CLng(fratello!OrdineVisualizzazione)
    fratello.Close: Set fratello = Nothing

    Set ws = DBEngine.Workspaces(0)
    ws.BeginTrans: inTrans = True
    db.Execute "UPDATE TabMenuLegacyConfig SET OrdineVisualizzazione=" & ordineVicino & _
        ", DaGestire=True WHERE ID=" & idVoce, DB_FAIL_ON_ERROR
    db.Execute "UPDATE TabMenuLegacyConfig SET OrdineVisualizzazione=" & Ordine & _
        ", DaGestire=True WHERE ID=" & idVicino, DB_FAIL_ON_ERROR
    ws.CommitTrans: inTrans = False
    SpostaVoceMenu = True
    Exit Function
EH:
    n = Err.Number: d = Err.Description
    On Error Resume Next
    If inTrans Then ws.Rollback
    If Not rs Is Nothing Then rs.Close
    If Not fratello Is Nothing Then fratello.Close
    On Error GoTo 0
    Err.Raise n, "SpostaVoceMenu", d
End Function

' Verifica e riallinea i fratelli dei menu con modifiche pendenti.
' La posizione fisica viene aggiornata solo quando la procedura di applicazione lo richiama.
Public Sub RiordinaMenuPendenti(ByVal soloVerifica As Boolean)
    On Error GoTo EH
    Dim db As Object, padri As Object, righe As Object, rsPadre As Object
    Dim barra As Object, ctlPadre As Object, ctl As Object
    Dim IdPadre As Long, Totale As Long, i As Long
    Dim esito As String, n As Long, d As String
    Dim tagAtteso As String, tagAttuale As String
    Set db = CurrentDb
    Set padri = db.OpenRecordset( _
        "SELECT DISTINCT IDPadre FROM TabMenuLegacyConfig " & _
        "WHERE DaGestire=True AND IDPadre Is Not Null " & _
        "AND (StatoVoce Is Null OR StatoVoce<>'DISMESSA')", DB_OPEN_SNAPSHOT)
    Do Until padri.EOF
        IdPadre = CLng(padri!IdPadre)
        Set rsPadre = db.OpenRecordset( _
            "SELECT * FROM TabMenuLegacyConfig WHERE ID=" & IdPadre, DB_OPEN_SNAPSHOT)
        If rsPadre.EOF Then Err.Raise vbObjectError + 9410, , "Padre non trovato: " & IdPadre
        Set barra = Application.CommandBars(CStr(rsPadre!nomeBarra))
        esito = ""
        Set ctlPadre = RisolviControlloMenuConfig(barra, rsPadre, esito)
        If ctlPadre Is Nothing Then Err.Raise vbObjectError + 9411, , "Padre " & IdPadre & ": " & esito
        Set righe = db.OpenRecordset( _
            "SELECT * FROM TabMenuLegacyConfig WHERE IDPadre=" & IdPadre & _
            " AND (StatoVoce Is Null OR StatoVoce<>'DISMESSA') " & _
            "ORDER BY OrdineVisualizzazione, ID", DB_OPEN_SNAPSHOT)
        Totale = 0
        Do Until righe.EOF
            Totale = Totale + 1
            righe.MoveNext
        Loop
        If ctlPadre.Controls.Count <> Totale Then
            Err.Raise vbObjectError + 9412, , _
                "Menu padre ID=" & IdPadre & ": controlli fisici " & ctlPadre.Controls.Count & _
                ", voci configurate " & Totale & ". Riordino annullato."
        End If
        If Totale > 0 Then
            righe.MoveFirst
            i = 1
            Do Until righe.EOF
                tagAtteso = CStr(Nz(righe!TagNuovo, ""))
                If Len(tagAtteso) = 0 Then Err.Raise vbObjectError + 9413, , "Tag mancante ID=" & righe!Id
                Set ctl = RisolviControlloMenuConfig(barra, righe, esito)
                If ctl Is Nothing Then Err.Raise vbObjectError + 9414, , "Voce " & righe!Id & ": " & esito
                If Not soloVerifica Then
                    If CLng(ctl.index) <> i Then ctl.Move Before:=i
                End If
                righe.MoveNext
                i = i + 1
            Loop
        End If
        righe.Close: Set righe = Nothing
        rsPadre.Close: Set rsPadre = Nothing
        Set ctlPadre = Nothing
        padri.MoveNext
    Loop
    padri.Close: Set padri = Nothing
    Exit Sub
EH:
    n = Err.Number: d = Err.Description
    On Error Resume Next
    If Not righe Is Nothing Then righe.Close
    If Not rsPadre Is Nothing Then rsPadre.Close
    If Not padri Is Nothing Then padri.Close
    On Error GoTo 0
    Err.Raise n, "RiordinaMenuPendenti", d
End Sub
