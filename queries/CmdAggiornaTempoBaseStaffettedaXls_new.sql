UPDATE
  TempoBaseStaffette
  INNER JOIN TempoBaseXls ON (
    TempoBaseStaffette.IdCategoria = TempoBaseXls.Cat
  )
  AND (
    TempoBaseStaffette.Gara = TempoBaseXls.Gara
  )
  AND (
    TempoBaseStaffette.IdVasca = TempoBaseXls.Vasca
  )
  AND (
    TempoBaseStaffette.Sesso = TempoBaseXls.Sesso
  )
SET
  TempoBaseStaffette.TempoBase = [TempoBaseXls]![Tempo],
  TempoBaseStaffette.Min = [TempoBaseXls]![Min],
  TempoBaseStaffette.Sec = [TempoBaseXls]![Sec],
  TempoBaseStaffette.Cent = [TempoBaseXls]![Cent];
