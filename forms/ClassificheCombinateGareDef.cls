Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

' =============================================================================
' ClassificheCombinateGareDef - gare di una classifica combinata a punti
' (sottomaschera di ClassificheCombinateDef, 26/12/2026). Il collegamento con la
' definizione (IdLocalità + Numero) lo fa Access con i campi collegati.
' =============================================================================

' Elenco a discesa: le gare individuali della manifestazione aperta, una volta
' sola anche se previste per tutti e due i sessi.
Private Sub Form_Open(Cancel As Integer)
    Me.IdGara.RowSource = "SELECT D.IdGara, D.Descrizione FROM Distanze AS D WHERE D.Staffetta=False AND D.IdGara IN " & _
        "(SELECT G.IdGara FROM [GareLocalità] AS G WHERE G.[IdLocalità]=" & Forms!LocalitàDati!IdLocalità & ") ORDER BY D.Ordinamento;"
End Sub

' La gara si puo' aggiungere solo a una definizione gia' registrata.
Private Sub Form_BeforeInsert(Cancel As Integer)
    If IsNull(Me.Parent!Numero) Then
        MsgBox "Scrivere prima la descrizione della classifica.", vbInformation, "Classifiche combinate a punti"
        Cancel = True
    End If
End Sub

' Messaggio chiaro al posto di quello di Access se la gara e' gia' in elenco
' (3022 = chiave doppia); per gli altri errori resta quello di Access.
Private Sub Form_Error(DataErr As Integer, Response As Integer)
    If DataErr = 3022 Then
        MsgBox "Questa gara e' gia' nell'elenco. Premere Esc per annullare la riga.", vbExclamation, "Classifiche combinate a punti"
        Response = acDataErrContinue
    End If
End Sub
