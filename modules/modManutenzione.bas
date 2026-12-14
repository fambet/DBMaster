Attribute VB_Name = "modManutenzione"

Option Compare Database
Option Explicit

Public gManutenzioneAttiva As Boolean


Public Function GetAllowBypassKey() As Boolean

    On Error GoTo GestioneErrore

    GetAllowBypassKey = _
        CBool(CurrentDb.Properties("AllowBypassKey"))

    Exit Function

GestioneErrore:
    GetAllowBypassKey = False

End Function


Public Sub AttivaModalitaManutenzione()

    On Error GoTo GestioneErrore

    Call AbilitaShift

    gManutenzioneAttiva = GetAllowBypassKey()

    Call AggiornaVisibilitaMenuApplicativo

    Exit Sub

GestioneErrore:

    MsgBox "Errore durante l'attivazione " & _
           "della modalità manutenzione:" & _
           vbCrLf & Err.Number & " - " & _
           Err.Description, vbExclamation

End Sub


Public Sub DisattivaModalitaManutenzione()

    On Error GoTo GestioneErrore

    Call DisabilitaShift

    gManutenzioneAttiva = GetAllowBypassKey()

    Call AggiornaVisibilitaMenuApplicativo

    Exit Sub

GestioneErrore:

    MsgBox "Errore durante la disattivazione " & _
           "della modalità manutenzione:" & _
           vbCrLf & Err.Number & " - " & _
           Err.Description, vbExclamation

End Sub


Public Sub InizializzaModalitaManutenzione()

    On Error GoTo GestioneErrore

    gManutenzioneAttiva = GetAllowBypassKey()

    Call AggiornaVisibilitaMenuApplicativo

    Exit Sub

GestioneErrore:

    MsgBox "Errore inizializzazione manutenzione:" & _
           vbCrLf & Err.Number & " - " & _
           Err.Description, vbExclamation

End Sub
