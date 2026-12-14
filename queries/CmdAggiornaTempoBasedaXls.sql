UPDATE
  TempoBaseXls
  INNER JOIN TempoBase ON (
    TempoBaseXls.Vasca = TempoBase.IdVasca
  )
  AND (
    TempoBaseXls.Gara = TempoBase.Gara
  )
  AND (
    TempoBaseXls.Sesso = TempoBase.Sesso
  )
  AND (
    TempoBaseXls.Cat = TempoBase.IdCategoria
  )
SET
  TempoBase.TempoBase = [TempoBaseXls]![Tempo],
  TempoBase.Min = [TempoBaseXls]![Min],
  TempoBase.Sec = [TempoBaseXls]![Sec],
  TempoBase.Cent = [TempoBaseXls]![Cent];
