UPDATE
  TempoBase
  LEFT JOIN TempoBaseXls ON (
    TempoBase.Gara = TempoBaseXls.Gara
  )
  AND (
    TempoBase.IdVasca = TempoBaseXls.Vasca
  )
  AND (
    TempoBase.IdCategoria = TempoBaseXls.Cat
  )
  AND (
    TempoBase.Sesso = TempoBaseXls.Sesso
  )
SET
  TempoBase.Min = 59,
  TempoBase.Sec = 59,
  TempoBase.Cent = 59
WHERE
  (
    (
      (TempoBaseXls.Vasca) Is Null
    )
    AND (
      (TempoBaseXls.Gara) Is Null
    )
    AND (
      (TempoBaseXls.Sesso) Is Null
    )
    AND (
      (TempoBaseXls.Cat) Is Null
    )
    AND (
      (TempoBase.IdVasca) = 25
    )
  );
