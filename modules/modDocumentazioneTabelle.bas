Attribute VB_Name = "modDocumentazioneTabelle"
Option Compare Database
Option Explicit

Public Sub EsportaDefinizioneTutteLeTabelle( _
    Optional ByVal percorsoFile As String = "", _
    Optional ByVal mostraAvanzamento As Boolean = False)

    Dim db As Object
    Dim tdf As Object
    Dim f As Integer
    Dim sOut As String
    Dim nTabelle As Long

    Set db = CurrentDb

    If Len(percorsoFile) = 0 Then
        percorsoFile = CurrentProject.path & "\Definizione_Tabelle_" & _
                       Format(Now, "yyyymmdd_hhnnss") & ".txt"
    End If

    sOut = ""
    sOut = sOut & "DOCUMENTAZIONE STRUTTURA TABELLE" & vbCrLf
    sOut = sOut & "Database: " & CurrentProject.FullName & vbCrLf
    sOut = sOut & "Data esportazione: " & Format(Now, "dd/mm/yyyy hh:nn:ss") & vbCrLf
    sOut = sOut & String(100, "=") & vbCrLf & vbCrLf

    For Each tdf In db.TableDefs

        If Not IsTabellaDiSistema(tdf) Then

            nTabelle = nTabelle + 1

            If mostraAvanzamento Then
                SysCmd acSysCmdSetStatus, _
                       "Esportazione definizione tabelle in corso: " & tdf.Name
                DoEvents
            End If

            sOut = sOut & EsportaDefinizioneSingolaTabella(db, tdf)
            sOut = sOut & vbCrLf & String(100, "=") & vbCrLf & vbCrLf

        End If

    Next tdf
    sOut = sOut & "Tabelle esportate: " & nTabelle & vbCrLf

    f = FreeFile
    Open percorsoFile For Output As #f
    Print #f, sOut
    Close #f

End Sub
Private Function EsportaDefinizioneSingolaTabella(ByVal db As Object, _
                                                  ByVal tdf As Object) As String

    Dim sOut As String

    sOut = ""
    sOut = sOut & "TABELLA: " & tdf.Name & vbCrLf
    sOut = sOut & String(100, "-") & vbCrLf

    sOut = sOut & "PROPRIETA' TABELLA" & vbCrLf
    sOut = sOut & "Nome: " & tdf.Name & vbCrLf
    sOut = sOut & "Attributi: " & tdf.Attributes & vbCrLf
    sOut = sOut & "Descrizione: " & GetTextProperty(tdf, "Description") & vbCrLf

    If Len(tdf.Connect) > 0 Then
        sOut = sOut & "Tabella collegata: Sì" & vbCrLf
        sOut = sOut & "Connect: " & tdf.Connect & vbCrLf
        sOut = sOut & "SourceTableName: " & tdf.SourceTableName & vbCrLf
    Else
        sOut = sOut & "Tabella collegata: No" & vbCrLf
    End If

    sOut = sOut & vbCrLf

    sOut = sOut & ScriviDefinizioneCampi(tdf)
    sOut = sOut & ScriviDefinizioneIndici(tdf)
    sOut = sOut & ScriviDefinizioneRelazioni(db, tdf.Name)

    EsportaDefinizioneSingolaTabella = sOut

End Function
Private Function ScriviDefinizioneCampi(ByVal tdf As Object) As String

    Dim fld As Object
    Dim sOut As String

    sOut = ""
    sOut = sOut & "CAMPI" & vbCrLf
    sOut = sOut & String(100, "-") & vbCrLf

    For Each fld In tdf.Fields

        sOut = sOut & "Campo: " & fld.Name & vbCrLf
        sOut = sOut & "  Tipo: " & NomeTipoDAO(fld.Type) & vbCrLf
        sOut = sOut & "  Tipo DAO: " & fld.Type & vbCrLf
        sOut = sOut & "  Dimensione: " & fld.Size & vbCrLf
        sOut = sOut & "  Obbligatorio: " & SiNo(fld.Required) & vbCrLf
        sOut = sOut & "  Consenti lunghezza zero: " & SiNo(GetBoolProperty(fld, "AllowZeroLength")) & vbCrLf
        sOut = sOut & "  Attributi: " & fld.Attributes & vbCrLf
        sOut = sOut & "  Valore predefinito: " & GetTextProperty(fld, "DefaultValue") & vbCrLf
        sOut = sOut & "  Regola di convalida: " & GetTextProperty(fld, "ValidationRule") & vbCrLf
        sOut = sOut & "  Messaggio convalida: " & GetTextProperty(fld, "ValidationText") & vbCrLf
        sOut = sOut & "  Descrizione: " & GetTextProperty(fld, "Description") & vbCrLf
        sOut = sOut & vbCrLf

    Next fld

    ScriviDefinizioneCampi = sOut & vbCrLf

End Function
Private Function ScriviDefinizioneIndici(ByVal tdf As Object) As String

    Dim idx As Object
    Dim sOut As String

    sOut = ""
    sOut = sOut & "INDICI" & vbCrLf
    sOut = sOut & String(100, "-") & vbCrLf

    If tdf.Indexes.Count = 0 Then
        sOut = sOut & "Nessun indice presente." & vbCrLf & vbCrLf
    Else

        For Each idx In tdf.Indexes

            sOut = sOut & "Indice: " & idx.Name & vbCrLf
            sOut = sOut & "  Campi: " & CampiIndice(idx) & vbCrLf
            sOut = sOut & "  Primary: " & SiNo(idx.Primary) & vbCrLf
            sOut = sOut & "  Unique: " & SiNo(idx.Unique) & vbCrLf
            sOut = sOut & "  Required: " & SiNo(idx.Required) & vbCrLf
            sOut = sOut & "  IgnoreNulls: " & SiNo(idx.IgnoreNulls) & vbCrLf
            sOut = sOut & "  Clustered: " & SiNo(idx.Clustered) & vbCrLf
            sOut = sOut & "  Foreign: " & SiNo(idx.Foreign) & vbCrLf
            sOut = sOut & vbCrLf

        Next idx

    End If

    ScriviDefinizioneIndici = sOut & vbCrLf

End Function
Private Function ScriviDefinizioneRelazioni(ByVal db As Object, _
                                            ByVal nomeTabella As String) As String

    Dim rel As Object
    Dim sOut As String
    Dim nRelazioni As Long

    sOut = ""
    sOut = sOut & "RELAZIONI" & vbCrLf
    sOut = sOut & String(100, "-") & vbCrLf

    For Each rel In db.Relations

        If rel.Table = nomeTabella Or rel.ForeignTable = nomeTabella Then

            nRelazioni = nRelazioni + 1

            sOut = sOut & "Relazione: " & rel.Name & vbCrLf
            sOut = sOut & "  Tabella primaria: " & rel.Table & vbCrLf
            sOut = sOut & "  Tabella collegata: " & rel.ForeignTable & vbCrLf
            sOut = sOut & "  Campi: " & CampiRelazione(rel) & vbCrLf
            sOut = sOut & "  Attributi: " & rel.Attributes & vbCrLf
            sOut = sOut & "  Integrità referenziale: " & SiNo((rel.Attributes And dbRelationDontEnforce) = 0) & vbCrLf
            sOut = sOut & "  Aggiorna a catena: " & SiNo((rel.Attributes And dbRelationUpdateCascade) <> 0) & vbCrLf
            sOut = sOut & "  Elimina a catena: " & SiNo((rel.Attributes And dbRelationDeleteCascade) <> 0) & vbCrLf
            sOut = sOut & vbCrLf

        End If

    Next rel

    If nRelazioni = 0 Then
        sOut = sOut & "Nessuna relazione presente per questa tabella." & vbCrLf & vbCrLf
    End If

    ScriviDefinizioneRelazioni = sOut & vbCrLf

End Function
Private Function IsTabellaDiSistema(ByVal tdf As Object) As Boolean

    If Left$(tdf.Name, 4) = "MSys" Then
        IsTabellaDiSistema = True
        Exit Function
    End If

    If Left$(tdf.Name, 1) = "~" Then
        IsTabellaDiSistema = True
        Exit Function
    End If

    If (tdf.Attributes And dbSystemObject) <> 0 Then
        IsTabellaDiSistema = True
        Exit Function
    End If

    IsTabellaDiSistema = False

End Function
Private Function NomeTipoDAO(ByVal Tipo As Integer) As String

    Select Case Tipo

        Case dbBoolean
            NomeTipoDAO = "Sì/No"

        Case dbByte
            NomeTipoDAO = "Byte"

        Case dbInteger
            NomeTipoDAO = "Intero"

        Case dbLong
            NomeTipoDAO = "Intero lungo"

        Case dbSingle
            NomeTipoDAO = "Precisione singola"

        Case dbDouble
            NomeTipoDAO = "Precisione doppia"

        Case dbCurrency
            NomeTipoDAO = "Valuta"

        Case dbDate
            NomeTipoDAO = "Data/Ora"

        Case dbText
            NomeTipoDAO = "Testo breve"

        Case dbLongBinary
            NomeTipoDAO = "Oggetto OLE / Binario"

        Case dbMemo
            NomeTipoDAO = "Testo lungo"

        Case dbGUID
            NomeTipoDAO = "GUID"

        Case dbDecimal
            NomeTipoDAO = "Decimale"

        Case dbAttachment
            NomeTipoDAO = "Allegato"

        Case dbComplexByte, dbComplexInteger, dbComplexLong, dbComplexSingle, _
             dbComplexDouble, dbComplexGUID, dbComplexDecimal, dbComplexText

            NomeTipoDAO = "Campo multivalore / complesso"

        Case Else
            NomeTipoDAO = "Tipo non riconosciuto (" & Tipo & ")"

    End Select

End Function


Private Function SiNo(ByVal valore As Boolean) As String

    If valore Then
        SiNo = "Sì"
    Else
        SiNo = "No"
    End If

End Function


Private Function GetTextProperty(ByVal obj As Object, ByVal nomeProprieta As String) As String

    On Error GoTo GestioneErrore

    If IsNull(obj.Properties(nomeProprieta)) Then
        GetTextProperty = ""
    Else
        GetTextProperty = CStr(obj.Properties(nomeProprieta))
    End If

    Exit Function

GestioneErrore:
    GetTextProperty = ""

End Function


Private Function GetBoolProperty(ByVal obj As Object, ByVal nomeProprieta As String) As Boolean

    On Error GoTo GestioneErrore

    GetBoolProperty = CBool(obj.Properties(nomeProprieta))
    Exit Function

GestioneErrore:
    GetBoolProperty = False

End Function


Private Function CampiIndice(ByVal idx As Object) As String

    Dim fld As Object
    Dim s As String

    For Each fld In idx.Fields

        If Len(s) > 0 Then s = s & ", "

        s = s & fld.Name

        If fld.Attributes <> 0 Then
            s = s & " [AttrCampoIndice=" & fld.Attributes & "]"
        End If

    Next fld

    CampiIndice = s

End Function


Private Function CampiRelazione(ByVal rel As Object) As String

    Dim fld As Object
    Dim s As String

    For Each fld In rel.Fields

        If Len(s) > 0 Then s = s & "; "

        s = s & fld.Name & " -> " & fld.ForeignName

    Next fld

    CampiRelazione = s

End Function
Public Function Menu_EsportaDefinizioneTabelle() As Boolean

    On Error GoTo GestioneErrore

    Dim percorsoFile As String

    percorsoFile = CurrentProject.path & "\Definizione_Tabelle_" & _
                   Format(Now, "yyyymmdd_hhnnss") & ".txt"

    DoCmd.Hourglass True
    SysCmd acSysCmdSetStatus, "Esportazione definizione tabelle in corso. Attendere..."
    DoEvents

    Call EsportaDefinizioneTutteLeTabelle(percorsoFile, True)

    SysCmd acSysCmdClearStatus
    DoCmd.Hourglass False

    MsgBox "Esportazione completata correttamente." & vbCrLf & _
           percorsoFile, vbInformation

    Menu_EsportaDefinizioneTabelle = True
    Exit Function

GestioneErrore:
    On Error Resume Next
    SysCmd acSysCmdClearStatus
    DoCmd.Hourglass False

    MsgBox "Errore durante l'esportazione della definizione tabelle:" & vbCrLf & _
           Err.Number & " - " & Err.Description, vbExclamation

    Menu_EsportaDefinizioneTabelle = False

End Function
