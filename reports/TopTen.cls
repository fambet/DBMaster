Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database   'Utilizza il tipo di ordinamento del database per i confronti fra stringhe
Option Explicit   ' obbligo di dichiarare le variabili (revisione fase 2, 16/12/2026)

Private Sub IntestazioneGruppo5_Format(Cancel As Integer, FormatCount As Integer)

'pagina = 1   ' rimossa in revisione: variabile mai usata (il report non ha numero di pagina)

End Sub

Private Sub Report_Close()

Forms!inizio.Visible = True

End Sub
