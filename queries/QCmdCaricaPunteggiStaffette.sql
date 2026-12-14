INSERT INTO PunteggiStaffette (
  IdLocalità, Graduatoria, Punteggio
)
SELECT
  [LocalitàImp] AS IdLocalità,
  PunteggiStandardStaffette.Graduatoria,
  PunteggiStandardStaffette.Punteggio
FROM
  PunteggiStandardStaffette;
