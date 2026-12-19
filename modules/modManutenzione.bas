Attribute VB_Name = "modManutenzione"

Option Compare Database
Option Explicit
' =============================================================================
' modManutenzione
'   Attivazione/disattivazione della modalita' manutenzione (tasto Shift
'   all'apertura abilitato = proprieta' AllowBypassKey) e aggiornamento del
'   menu di conseguenza.
'
' REGISTRO MODIFICHE
'   19/12/2026  Il menu si aggiorna con la gestione da tabella comune a
'               DBMeeting (DBMMenuAggiornaStato / DBMMenuAggiornaInizio)
'               invece della vecchia AggiornaVisibilitaMenuApplicativo.
' =============================================================================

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

    Call AggiornaMenuManutenzione(True)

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

    Call AggiornaMenuManutenzione(True)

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

    ' Da Inizio.Form_Load: solo lo stato delle voci; il titolo lo aggiorna
    ' subito dopo Inizio.Form_Activate (in Form_Load la maschera non e'
    ' ancora pienamente accessibile).
    Call AggiornaMenuManutenzione(False)

    Exit Sub

GestioneErrore:

    MsgBox "Errore inizializzazione manutenzione:" & _
           vbCrLf & Err.Number & " - " & _
           Err.Description, vbExclamation

End Sub


' -----------------------------------------------------------------------------
' AggiornaMenuManutenzione
'   Ricalcola le voci del menu gestite da tabella (modDBMGestioneMenu) e, se
'   aggiornaTitolo = True, il titolo "DBMaster - Manutenzione" della finestra
'   e della maschera Inizio (modDBMEditorMenu).
'   DBMMenuAggiornaStato non genera errori: se qualcosa non va mostra lui
'   il messaggio e lascia il menu com'era.
' -----------------------------------------------------------------------------
Private Sub AggiornaMenuManutenzione(ByVal aggiornaTitolo As Boolean)
    Call DBMMenuAggiornaStato
    If aggiornaTitolo Then Call DBMMenuAggiornaInizio
End Sub
