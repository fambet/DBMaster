Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database   'Utilizza il tipo di ordinamento del database per i confronti fra stringhe

Private Sub IntestazioneGruppo5_Format(Cancel As Integer, FormatCount As Integer)

pagina = 1

End Sub

Private Sub Report_Close()

Forms!inizio.Visible = True

End Sub
