Attribute VB_Name = "modVistaMenuApplicativo"

Option Compare Database
Option Explicit

' ============================================================
' modVistaMenuApplicativo
'
' Supporto alla maschera grafica di gestione menu.
' Ricostruisce percorso e ordinamento tramite IDPadre.
'
' Non modifica né tabelle né CommandBars,
' salvo la creazione della query di consultazione.
' ============================================================

Private Const TABELLA_MENU As String = "TabMenuLegacyConfig"


Public Function PercorsoGerarchicoMenu( _
    ByVal idVoce As Long) As String

    On Error GoTo GestioneErrore

    Dim idCorrente As Long
    Dim IdPadre As Variant
    Dim Caption As String
    Dim risultato As String
    Dim visitati As Object

    Set visitati = CreateObject("Scripting.Dictionary")

    idCorrente = idVoce

    Do While idCorrente > 0

        If visitati.Exists(CStr(idCorrente)) Then
            Err.Raise vbObjectError + 8101, , _
                "Riferimento circolare. ID=" & idCorrente
        End If

        visitati.Add CStr(idCorrente), True

        If visitati.Count > 30 Then
            Err.Raise vbObjectError + 8102, , _
                "Gerarchia troppo profonda."
        End If

        Caption = Nz(DLookup( _
            "Caption", TABELLA_MENU, _
            "ID=" & idCorrente), "")

        Caption = Replace(Caption, "&", "")

        If Len(risultato) = 0 Then
            risultato = Caption
        Else
            risultato = Caption & " > " & risultato
        End If

        IdPadre = DLookup( _
            "IDPadre", TABELLA_MENU, _
            "ID=" & idCorrente)

        If IsNull(IdPadre) Then
            Exit Do
        End If

        idCorrente = CLng(IdPadre)

    Loop

    PercorsoGerarchicoMenu = risultato
    Exit Function

GestioneErrore:
    PercorsoGerarchicoMenu = _
        "[ERRORE GERARCHIA ID " & idVoce & "]"

End Function


Public Function ChiaveOrdineGerarchicoMenu( _
    ByVal idVoce As Long) As String

    On Error GoTo GestioneErrore

    Dim idCorrente As Long
    Dim IdPadre As Variant
    Dim Ordine As Long
    Dim risultato As String
    Dim visitati As Object

    Set visitati = CreateObject("Scripting.Dictionary")

    idCorrente = idVoce

    Do While idCorrente > 0

        If visitati.Exists(CStr(idCorrente)) Then
            Err.Raise vbObjectError + 8201, , _
                "Riferimento circolare."
        End If

        visitati.Add CStr(idCorrente), True

        If visitati.Count > 30 Then
            Err.Raise vbObjectError + 8202, , _
                "Gerarchia troppo profonda."
        End If

        Ordine = CLng(Nz(DLookup( _
            "OrdineVisualizzazione", _
            TABELLA_MENU, _
            "ID=" & idCorrente), 0))

        If Ordine < 0 Then
            Err.Raise vbObjectError + 8203, , _
                "Ordine negativo non valido."
        End If

        If Len(risultato) = 0 Then
            risultato = Format$(Ordine, "000000") & _
                        "_" & Format$(idCorrente, "000000")
        Else
            risultato = Format$(Ordine, "000000") & _
                        "_" & Format$(idCorrente, "000000") & _
                        "." & risultato
        End If

        IdPadre = DLookup( _
            "IDPadre", TABELLA_MENU, _
            "ID=" & idCorrente)

        If IsNull(IdPadre) Then
            Exit Do
        End If

        idCorrente = CLng(IdPadre)

    Loop

    ChiaveOrdineGerarchicoMenu = risultato
    Exit Function

GestioneErrore:
    ChiaveOrdineGerarchicoMenu = _
        "ZZZZZZ_" & Format$(idVoce, "000000")

End Function


Public Sub CreaQueryVistaMenu()

    On Error GoTo GestioneErrore

    Dim db As Object
    Dim qdf As Object
    Dim sql As String

    Set db = CurrentDb

    sql = _
        "SELECT ID, IDPadre, Caption, TagNuovo, " & _
        "TipoControlloCodice, " & _
        "OrdineVisualizzazione, " & _
        "SoloInManutenzione, " & _
        "RichiedeManifestazione, " & _
        "PercorsoGerarchicoMenu([ID]) AS Percorso, " & _
        "ChiaveOrdineGerarchicoMenu([ID]) AS ChiaveOrdine " & _
        "FROM TabMenuLegacyConfig " & _
        "WHERE TagNuovo Is Not Null " & _
        "AND Len(Trim(TagNuovo))>0 " & _
        "AND (StatoVoce Is Null " & _
        "OR StatoVoce <> 'DISMESSA') " & _
        "ORDER BY " & _
        "ChiaveOrdineGerarchicoMenu([ID]);"

    On Error Resume Next
    db.QueryDefs.Delete "qryVistaGerarchicaMenu"
    On Error GoTo GestioneErrore

    Set qdf = db.CreateQueryDef( _
        "qryVistaGerarchicaMenu", sql)

    MsgBox _
        "Query qryVistaGerarchicaMenu creata." & _
        vbCrLf & _
        "Nessuna modifica ai menu.", _
        vbInformation

    Exit Sub

GestioneErrore:

    MsgBox "Errore creazione vista menu:" & _
           vbCrLf & Err.Number & " - " & _
           Err.Description, vbExclamation

End Sub
