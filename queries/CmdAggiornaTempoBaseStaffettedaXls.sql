UPDATE
  TempoBaseStaffette
  INNER JOIN TempoBaseStaffetteXls ON (
    TempoBaseStaffette.Gara = TempoBaseStaffetteXls.Gara
  )
  AND (
    TempoBaseStaffette.IdVasca = TempoBaseStaffetteXls.Vasca
  )
  AND (
    TempoBaseStaffette.IdCategoria = TempoBaseStaffetteXls.Cat
  )
  AND (
    TempoBaseStaffette.Sesso = TempoBaseStaffetteXls.Sesso
  )
SET
  TempoBaseStaffette.TempoBase = [TempoBaseStaffetteXls]![Tempo],
  TempoBaseStaffette.Min = [TempoBaseStaffetteXls]![Min],
  TempoBaseStaffette.Sec = [TempoBaseStaffetteXls]![Sec],
  TempoBaseStaffette.Cent = [TempoBaseStaffetteXls]![Cent];
