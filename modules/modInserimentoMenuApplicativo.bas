Attribute VB_Name = "modInserimentoMenuApplicativo"
Option Compare Database
Option Explicit

' Solo tabella di configurazione: nessuna modifica alla CommandBar.
' Per la creazione reale serve un successivo adeguamento del motore di applicazione.
Private Const DB_DYNASET As Long = 2
Private Const DB_SNAPSHOT As Long = 4

Public Function InserisciNuovaVoceMenu( _
    ByVal IdPadre As Long, ByVal Tipo As Long, _
    ByVal captionNuova As String, ByVal azioneNuova As String, _
    ByVal tooltipNuovo As String, ByVal inizioGruppo As Boolean, _
    ByVal soloManutenzione As Boolean, _
    ByVal RichiedeManifestazione As Boolean) As Long

    Dim db As Object, padre As Object, rs As Object, tags As Object
    Dim nomeBarra As String, tag As String, valore As String
    Dim massimo As Long, Numero As Long, Ordine As Long
    Dim percorsoPadre As String, percorsoPopupPadre As String
    Dim nErr As Long, dErr As String

    On Error GoTo GestioneErrore
    captionNuova = Trim$(captionNuova)
    azioneNuova = Trim$(azioneNuova)
    If IdPadre <= 0 Then Err.Raise vbObjectError + 8801, , "Scegliere un menu padre."
    If Tipo <> 1 And Tipo <> 10 Then Err.Raise vbObjectError + 8802, , "Tipo non valido."
    If Len(captionNuova) = 0 Then Err.Raise vbObjectError + 8803, , "Caption obbligatoria."
    If Tipo = 1 And Len(azioneNuova) = 0 Then Err.Raise vbObjectError + 8804, , "OnAction obbligatoria per i comandi."
    If Tipo = 10 And Len(azioneNuova) > 0 Then Err.Raise vbObjectError + 8805, , "OnAction non ammessa per i sottomenu."
    If InStr(1, azioneNuova, "#NOME?", vbTextCompare) > 0 Then Err.Raise vbObjectError + 8806, , "OnAction non valida."

    Set db = CurrentDb
    Set padre = db.OpenRecordset("SELECT * FROM TabMenuLegacyConfig WHERE ID=" & IdPadre, DB_SNAPSHOT)
    If padre.EOF Then Err.Raise vbObjectError + 8807, , "Menu padre inesistente."
    If CLng(Nz(padre.Fields("TipoControlloCodice").Value, 0)) <> 10 Then _
        Err.Raise vbObjectError + 8808, , "Il padre non e' un popup."
    If UCase$(Trim$(Nz(padre.Fields("StatoVoce").Value, ""))) = "DISMESSA" Or _
       UCase$(Trim$(Nz(padre.Fields("StatoVoce").Value, ""))) = "NUOVA" Then _
        Err.Raise vbObjectError + 8809, , "Il padre deve essere gia' attivo nella CommandBar."
    nomeBarra = Nz(padre.Fields("NomeBarra").Value, "")
    percorsoPadre = Nz(padre.Fields("PercorsoCompleto").Value, "")
    percorsoPopupPadre = Nz(padre.Fields("PercorsoPopup").Value, "")
    If Len(nomeBarra) = 0 Or Len(percorsoPadre) = 0 Then _
        Err.Raise vbObjectError + 8810, , "Configurazione del padre incompleta."

    ' Il massimo include anche Tag di voci dismesse: non si riciclano.
    Set tags = db.OpenRecordset("SELECT TagNuovo FROM TabMenuLegacyConfig", DB_SNAPSHOT)
    Do Until tags.EOF
        valore = Nz(tags.Fields("TagNuovo").Value, "")
        If UCase$(Left$(valore, 6)) = "MNUDBN" Then
            valore = Mid$(valore, 7)
            If Len(valore) > 0 And valore Like String$(Len(valore), "#") Then
                If Len(valore) <= 8 Then
                    Numero = CLng(valore)
                    If Numero > massimo Then massimo = Numero
                End If
            End If
        End If
        tags.MoveNext
    Loop
    tags.Close: Set tags = Nothing
    tag = "mnuDBN" & Format$(massimo + 1, "0000")
    Ordine = CLng(Nz(DMax("OrdineVisualizzazione", "TabMenuLegacyConfig", _
        "IDPadre=" & IdPadre & " AND (StatoVoce Is Null OR StatoVoce<>'DISMESSA')"), 0)) + 1

    Set rs = db.OpenRecordset("TabMenuLegacyConfig", DB_DYNASET)
    rs.AddNew
    rs.Fields("NomeBarra").Value = nomeBarra
    rs.Fields("Caption").Value = captionNuova
    rs.Fields("TooltipText").Value = tooltipNuovo
    rs.Fields("OnAction").Value = azioneNuova
    rs.Fields("TipoControlloCodice").Value = Tipo
    rs.Fields("IDPadre").Value = IdPadre
    rs.Fields("Livello").Value = CLng(Nz(padre.Fields("Livello").Value, 0)) + 1
    rs.Fields("OrdineVisualizzazione").Value = Ordine
    rs.Fields("PercorsoCompleto").Value = percorsoPadre & " > " & captionNuova
    rs.Fields("PercorsoPopup").Value = percorsoPadre
    rs.Fields("MenuPrincipale").Value = Nz(padre.Fields("MenuPrincipale").Value, "")
    rs.Fields("TagNuovo").Value = tag
    rs.Fields("TagVoce").Value = tag
    rs.Fields("BeginGroup").Value = inizioGruppo
    rs.Fields("SoloInManutenzione").Value = soloManutenzione
    rs.Fields("RichiedeManifestazione").Value = RichiedeManifestazione
    rs.Fields("StatoVoce").Value = "NUOVA"
    rs.Fields("DaGestire").Value = True
    rs.Update
    rs.Bookmark = rs.LastModified
    InserisciNuovaVoceMenu = CLng(rs.Fields("ID").Value)
    rs.Close: Set rs = Nothing
    padre.Close: Set padre = Nothing
    Set db = Nothing
    Exit Function

GestioneErrore:
    nErr = Err.Number: dErr = Err.Description
    On Error Resume Next
    If Not rs Is Nothing Then
        If rs.EditMode <> 0 Then rs.CancelUpdate
        rs.Close
    End If
    If Not padre Is Nothing Then padre.Close
    If Not tags Is Nothing Then tags.Close
    On Error GoTo 0
    Err.Raise nErr, "InserisciNuovaVoceMenu", dErr
End Function
