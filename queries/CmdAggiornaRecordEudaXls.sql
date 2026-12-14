UPDATE
  Rec_EuropeiXls
  INNER JOIN TempirecordEu ON (
    Rec_EuropeiXls.Categoria = TempirecordEu.IdCategoria
  )
  AND (
    Rec_EuropeiXls.Sesso = TempirecordEu.Sesso
  )
  AND (
    Rec_EuropeiXls.Vasca = TempirecordEu.IdVasca
  )
  AND (
    Rec_EuropeiXls.Gara = TempirecordEu.Gara
  )
SET
  TempirecordEu.TempoRecord = [Rec_EuropeiXls]![Tempo],
  TempirecordEu.Min = [Rec_EuropeiXls]![Min],
  TempirecordEu.Sec = [Rec_EuropeiXls]![Sec],
  TempirecordEu.Cent = [Rec_EuropeiXls]![Cent];
