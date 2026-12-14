INSERT INTO Punteggi (
  IdLocalità, Graduatoria, Punteggio
)
SELECT
  [LocalitàImp] AS IdLocalità,
  PunteggiStandard.Graduatoria,
  PunteggiStandard.Punteggio
FROM
  PunteggiStandard;
