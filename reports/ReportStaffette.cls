Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database   'Utilizza il tipo di ordinamento del database per i confronti fra stringhe
Option Explicit   ' obbligo di dichiarare le variabili (revisione fase 2, 16/12/2026)

Private Sub Detail1_Format(Cancel As Integer, FormatCount As Integer)
    ' descrizione della squalifica al posto del tempo (vedi modTracciatoFin)
    AdattaColonnaTempo Me.TempoGaraTxt, Me.Punteggio
End Sub
