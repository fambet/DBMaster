Attribute VB_Name = "modGestioneMenuDaTabella"
Option Compare Database
Option Explicit

' Risoluzione dei controlli, senza scritture.
' Verifica ed applicazione sono centralizzate in modApplicaMenuLegacyDaTabella.
Private Const MSO_POPUP As Long = 10

Public Sub VerificaConfigurazioneMenuLegacy()
    Call VerificaModifichePendentiMenuLegacy
End Sub

Public Function RisolviControlloMenuConfig( _
    ByVal barra As Object, ByVal rs As Object, ByRef esito As String) As Object

    On Error GoTo EH
    Dim nuovo As String, storico As String, attuale As String
    Dim n As Long, candidato As Object
    nuovo = Trim$(CStr(Nz(rs.Fields("TagNuovo").Value, "")))
    storico = Trim$(CStr(Nz(rs.Fields("TagOriginale").Value, "")))
    attuale = Trim$(CStr(Nz(rs.Fields("TagVoce").Value, "")))
    If Len(nuovo) > 0 Then
        n = 0
        CercaTagRicorsivo barra.Controls, nuovo, candidato, n
        If n > 1 Then
            esito = "TAG_NUOVO_DUPLICATO"
            Exit Function
        End If
        If n = 1 Then
            ' Con Tag permanente non si confronta la Caption:
            ' potrebbe essere stata modificata ma non ancora applicata.
            If CLng(candidato.Type) <> CLng(Nz(rs.Fields("TipoControlloCodice").Value, 0)) Then
                esito = "TIPO_DIFFERENTE"
                Exit Function
            End If
            Set RisolviControlloMenuConfig = candidato
            esito = "TROVATO_TAG_NUOVO"
            Exit Function
        End If
        esito = "TAG_NUOVO_NON_TROVATO"
        Exit Function
    End If

    ' Prima della rinomina i Tag originali possono anche essere vuoti.
    Set candidato = CercaPerPercorsoStorico(barra, rs, esito)
    If candidato Is Nothing Then Exit Function
    If Not ValidaControllo(candidato, rs, esito) Then Exit Function

    Dim tagLetto As String
    tagLetto = Trim$(CStr(Nz(candidato.tag, "")))
    If Len(tagLetto) > 0 Then
        If StrComp(tagLetto, storico, vbTextCompare) <> 0 And _
           StrComp(tagLetto, attuale, vbTextCompare) <> 0 Then
            esito = "TAG_STORICO_INATTESO"
            Exit Function
        End If
    ElseIf Len(storico) > 0 Then
        esito = "TAG_STORICO_MANCANTE"
        Exit Function
    End If
    Set RisolviControlloMenuConfig = candidato
    esito = "TROVATO_PERCORSO"
    Exit Function
EH:
    esito = "ERRORE_" & Err.Number & ": " & Err.Description
End Function

Private Sub CercaTagRicorsivo(ByVal controlli As Object, ByVal tag As String, _
                              ByRef risultato As Object, ByRef n As Long)
    Dim ctl As Object
    For Each ctl In controlli
        If StrComp(CStr(Nz(ctl.tag, "")), tag, vbTextCompare) = 0 Then
            n = n + 1
            Set risultato = ctl
        End If
        If ctl.Type = MSO_POPUP Then
            CercaTagRicorsivo ctl.Controls, tag, risultato, n
        End If
    Next ctl
End Sub

Private Function CercaPerPercorsoStorico(ByVal barra As Object, ByVal rs As Object, _
                                         ByRef esito As String) As Object
    Dim Percorso As String, parti() As String
    Dim controlli As Object, ctl As Object, trovato As Object
    Dim i As Long, n As Long, Cap As String, indice As Long
    Percorso = CStr(Nz(rs.Fields("PercorsoPopup").Value, ""))
    Set controlli = barra.Controls
    If Len(Trim$(Percorso)) > 0 Then
        parti = Split(Percorso, "|")
        For i = LBound(parti) To UBound(parti)
            n = 0
            Set trovato = Nothing
            For Each ctl In controlli
                If ctl.Type = MSO_POPUP Then
                    If NormalizzaCaptionConfig(CStr(ctl.Caption)) = _
                       NormalizzaCaptionConfig(parti(i)) Then
                        n = n + 1
                        Set trovato = ctl
                    End If
                End If
            Next ctl
            If n <> 1 Then
                esito = "POPUP_MANCANTE_O_AMBIGUO"
                Exit Function
            End If
            Set controlli = trovato.Controls
        Next i
    End If
    Cap = CStr(Nz(rs.Fields("Caption").Value, ""))
    indice = CLng(Nz(rs.Fields("Indice").Value, 0))
    n = 0
    Set trovato = Nothing
    For Each ctl In controlli
        If NormalizzaCaptionConfig(CStr(ctl.Caption)) = NormalizzaCaptionConfig(Cap) Then
            If indice < 1 Or ctl.index = indice Then
                n = n + 1
                Set trovato = ctl
            End If
        End If
    Next ctl
    If n <> 1 Then
        esito = "VOCE_MANCANTE_O_AMBIGUA"
        Exit Function
    End If
    Set CercaPerPercorsoStorico = trovato
End Function

Private Function ValidaControllo(ByVal ctl As Object, ByVal rs As Object, _
                                 ByRef esito As String) As Boolean
    Dim Codice As Long
    If NormalizzaCaptionConfig(CStr(ctl.Caption)) <> _
       NormalizzaCaptionConfig(CStr(Nz(rs.Fields("Caption").Value, ""))) Then
        esito = "CAPTION_DIFFERENTE"
        Exit Function
    End If
    Codice = CLng(Nz(rs.Fields("TipoControlloCodice").Value, 0))
    If Codice > 0 And CLng(ctl.Type) <> Codice Then
        esito = "TIPO_DIFFERENTE"
        Exit Function
    End If
    ValidaControllo = True
End Function

Private Function NormalizzaCaptionConfig(ByVal testo As String) As String
    testo = Replace(testo, "&", "")
    testo = Replace(testo, "...", "")
    NormalizzaCaptionConfig = UCase$(Trim$(testo))
End Function
