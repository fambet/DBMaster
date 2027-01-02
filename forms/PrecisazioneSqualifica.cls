Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database
Option Explicit
' =============================================================================
' PrecisazioneSqualifica   (creata il 02/01/2027, richiesta di Fabio)
'
'   Finestra per scrivere il testo facoltativo accanto alla descrizione della
'   squalifica. La apre solo modNotaSqualifica.ChiediNotaSqualifica, che ne
'   legge la risposta: qui non si scrive in archivio.
'   Invio = conferma, Esc = annulla, casella vuota = toglie la nota.
'   I quattro pulsanti delle frazioni si vedono solo nelle gare miste.
'   File IDENTICO in DBMeeting e in DBMaster.
' =============================================================================

Private Sub Form_Load()
    Dim Nome As Variant
    On Error GoTo errore
    Me!AtletaTxt.Caption = Replace(NotaSqAtleta(), "&", "&&")       ' & da sola sottolinea la lettera dopo
    Me!Ufficiale.Caption = NotaSqAnteprima("")
    Me!Testo = NotaSqTesto()
    For Each Nome In Array("Farfalla", "Dorso", "Rana", "StileLibero")
        Me(Nome).Visible = NotaSqMisti()
    Next Nome
    MostraAnteprima NotaSqTesto()
    Exit Sub
errore:
    GestisciErrore "PrecisazioneSqualifica.Form_Load"
End Sub

Private Sub Testo_Change()
    MostraAnteprima Me!Testo.Text                 ' .Text = quello che si sta scrivendo
End Sub

' Riga "Nelle stampe": com'e' e, se il testo e' troppo lungo, l'avviso.
Private Sub MostraAnteprima(ByVal scritto As String)
    Dim lunghezza As Long
    lunghezza = Len(PulisciNotaSqualifica(scritto))
    Me!Anteprima.Caption = Replace(NotaSqAnteprima(scritto), "&", "&&")
    Me!Avviso.Caption = IIf(lunghezza > NOTA_SQ_MAX, "Troppo lungo: " & lunghezza & " caratteri, massimo " & NOTA_SQ_MAX & ".", "")
End Sub

Private Sub Farfalla_Click()
    Frazione "farfalla"
End Sub

Private Sub Dorso_Click()
    Frazione "dorso"
End Sub

Private Sub Rana_Click()
    Frazione "rana"
End Sub

Private Sub StileLibero_Click()
    Frazione "stile libero"
End Sub

' Aggiunge la frazione e torna sulla casella, pronti a completare o confermare.
Private Sub Frazione(ByVal Stile As String)
    Me!Testo = AggiungiFrazione(Nz(Me!Testo, ""), Stile)
    MostraAnteprima Nz(Me!Testo, "")
    Me!Testo.SetFocus
    Me!Testo.SelStart = Len(Me!Testo.Text)
End Sub

Private Sub Conferma_Click()
    Dim scritto As String
    Me!Conferma.SetFocus                          ' con Invio il testo va prima registrato nella casella
    scritto = PulisciNotaSqualifica(Nz(Me!Testo, ""))
    If Len(scritto) > NOTA_SQ_MAX Then
        Beep
        MostraAnteprima scritto
        Me!Testo.SetFocus
        Exit Sub
    End If
    NotaSqConferma scritto
    DoCmd.Close acForm, Me.Name
End Sub

Private Sub Annulla_Click()
    DoCmd.Close acForm, Me.Name
End Sub
