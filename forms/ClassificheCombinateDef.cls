Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

' =============================================================================
' ClassificheCombinateDef - definizione delle classifiche combinate a punti
' della manifestazione aperta (26/12/2026). Regole, calcolo, stampa e pagine
' online sono in modClassificheCombinate: qui c'e' solo la maschera.
'   Un record = una definizione (al massimo CLCOMB_MAX = 5).
'   Sottomaschera Gare = le gare da sommare (almeno 2).
'   "Pubblicata online" decide che cosa si vede sul sito: ha effetto quando
'   si preme AGGIORNA PUBBLICAZIONE WEB (o si ricrea l'indice online).
' Si apre da menu con =ApriForm("ClassificheCombinateDef").
' =============================================================================

Private Const TITOLO_MSG As String = "Classifiche combinate a punti"
Private idManifestazione As Long

Private Sub Form_Open(Cancel As Integer)
    If SysCmd(acSysCmdGetObjectState, acForm, "LocalitàDati") = 0 Then
        MsgBox "Aprire prima la manifestazione.", vbExclamation, TITOLO_MSG
        Cancel = True
        Exit Sub
    End If
    idManifestazione = Forms!LocalitàDati!IdLocalità
    Me.RecordSource = "SELECT ClassificheCombinate.* FROM ClassificheCombinate WHERE ClassificheCombinate.[IdLocalità]=" & _
                      idManifestazione & " ORDER BY ClassificheCombinate.Numero;"
    Me.Caption = TITOLO_MSG & " - " & Nz(Forms!LocalitàDati!Località, "")
    LimitaDefinizioni
End Sub

' Arrivati al massimo non si possono aggiungere altre definizioni.
Private Sub LimitaDefinizioni()
    Me.AllowAdditions = (DCount("*", "ClassificheCombinate", "[IdLocalità]=" & idManifestazione) < CLCOMB_MAX)
End Sub

' Senza una definizione registrata i pulsanti non hanno su che cosa lavorare.
Private Sub Form_Current()
    ' il cursore non puo' stare su un pulsante che si sta per disattivare; in
    ' apertura la maschera puo' non accettarlo ancora, e non e' un problema
    On Error Resume Next
    Me.Descrizione.SetFocus
    On Error GoTo 0
    Me.Anteprima.Enabled = Not Me.NewRecord
    Me.Pdf.Enabled = Not Me.NewRecord
    Me.Elimina.Enabled = Not Me.NewRecord
End Sub

' Nuova definizione: primo numero libero da 1 a 5 (si riusano quelli eliminati).
Private Sub Form_BeforeInsert(Cancel As Integer)
    Dim n As Integer
    For n = 1 To CLCOMB_MAX
        If DCount("*", "ClassificheCombinate", "[IdLocalità]=" & idManifestazione & " AND Numero=" & n) = 0 Then
            Me!IdLocalità = idManifestazione
            Me!Numero = n
            Exit Sub
        End If
    Next n
    MsgBox "Ci sono gia' " & CLCOMB_MAX & " classifiche: e' il massimo.", vbInformation, TITOLO_MSG
    Cancel = True
End Sub

Private Sub Form_BeforeUpdate(Cancel As Integer)
    Dim manca As String
    If Len(Trim$(Nz(Me.Descrizione, ""))) = 0 Then
        manca = "Scrivere la descrizione della classifica."
    ElseIf IsNull(Me.Sesso) Then
        manca = "Indicare per chi vale la classifica."
    ElseIf Nz(Me.AtletiDaStampare, 0) < 1 Then
        manca = "Indicare quanti atleti stampare (almeno 1)."
    End If
    If Len(manca) > 0 Then
        MsgBox manca, vbExclamation, TITOLO_MSG
        Cancel = True
    End If
End Sub

Private Sub Form_AfterInsert()
    LimitaDefinizioni
    Me.Anteprima.Enabled = True
    Me.Pdf.Enabled = True
    Me.Elimina.Enabled = True
End Sub

' Registra le modifiche. False se i dati sono incompleti: il messaggio l'ha
' gia' dato Form_BeforeUpdate (2101 = registrazione annullata).
Private Function Registrata() As Boolean
On Error GoTo errore
    If Me.Dirty Then Me.Dirty = False
    Registrata = True
    Exit Function
errore:
    If Err.Number <> 2101 Then GestisciErrore "ClassificheCombinateDef.Registrata"
End Function

' Le gare si collegano a una definizione gia' registrata: entrando fra le gare
' la si registra; se manca la descrizione si torna li'.
Private Sub Gare_Enter()
    If Not Registrata() Then
        Me.Descrizione.SetFocus
    ElseIf Me.NewRecord Then
        MsgBox "Scrivere prima la descrizione della classifica.", vbInformation, TITOLO_MSG
        Me.Descrizione.SetFocus
    End If
End Sub

Private Sub Anteprima_Click()
On Error GoTo errore
    If Not Registrata() Then Exit Sub
    ClCombAnteprima idManifestazione, Me!Numero
    Exit Sub
errore:
    GestisciErrore "ClassificheCombinateDef.Anteprima_Click"
End Sub

Private Sub Pdf_Click()
On Error GoTo errore
    If Not Registrata() Then Exit Sub
    ClCombPdf idManifestazione, Me!Numero
    Exit Sub
errore:
    GestisciErrore "ClassificheCombinateDef.Pdf_Click", "se il PDF e' aperto chiuderlo e riprovare"
End Sub

' Elimina la definizione; le sue gare spariscono con la relazione a catena.
Private Sub Elimina_Click()
On Error GoTo errore
    Dim avviso As String
    If Me.NewRecord Then Exit Sub
    If Me!Pubblicata Then avviso = vbCrLf & vbCrLf & "E' pubblicata: dopo premere AGGIORNA PUBBLICAZIONE WEB per toglierla dal sito."
    If MsgBox("Eliminare la classifica """ & Me!Descrizione & """?" & vbCrLf & "I risultati delle gare non si toccano." & avviso, _
              vbQuestion + vbYesNo + vbDefaultButton2, TITOLO_MSG) <> vbYes Then Exit Sub
    If Me.Dirty Then Me.Undo
    CurrentDb.Execute "DELETE FROM ClassificheCombinate WHERE [IdLocalità]=" & idManifestazione & " AND Numero=" & Me!Numero, DbFailOnError
    LimitaDefinizioni
    Me.Requery
    Exit Sub
errore:
    GestisciErrore "ClassificheCombinateDef.Elimina_Click"
End Sub

' Come il pulsante omonimo dei link aggiuntivi: ricrea e invia l'indice online.
' Nuoto.CreaIndiceGare ricalcola e pubblica anche le classifiche combinate.
Private Sub AggiornaWeb_Click()
On Error GoTo errore
    If Not Registrata() Then Exit Sub
    DoCmd.Hourglass True
    Forms!LocalitàDati!risultatiWeb = 1
    Call CreaIndiceGare
    RipristinaAmbiente                     ' CreaIndiceGare lascia spenti gli avvisi di Access
    MsgBox "Pubblicazione aggiornata.", vbInformation, TITOLO_MSG
    Exit Sub
errore:
    GestisciErrore "ClassificheCombinateDef.AggiornaWeb_Click"
End Sub

Private Sub Esci_Click()
On Error GoTo errore
    If Not Registrata() Then Exit Sub      ' dati incompleti: si resta sulla maschera
    DoCmd.Close acForm, Me.Name
    Exit Sub
errore:
    GestisciErrore "ClassificheCombinateDef.Esci_Click"
End Sub

Private Sub Form_Close()
    Call ChiudiMaschera(Me.OpenArgs, Me.Name)
End Sub
