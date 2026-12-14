UPDATE
  Rec_ItalianiXls
  INNER JOIN TempiRecordIt ON (
    Rec_ItalianiXls.Categoria = TempiRecordIt.IdCategoria
  )
  AND (
    Rec_ItalianiXls.Sesso = TempiRecordIt.Sesso
  )
  AND (
    Rec_ItalianiXls.Vasca = TempiRecordIt.IdVasca
  )
  AND (
    Rec_ItalianiXls.Gara = TempiRecordIt.Gara
  )
SET
  TempiRecordIt.TempoRecord = [Rec_ItalianiXls]![Tempo],
  TempiRecordIt.Min = [Rec_ItalianiXls]![Min],
  TempiRecordIt.Sec = [Rec_ItalianiXls]![Sec],
  TempiRecordIt.Cent = [Rec_ItalianiXls]![Cent];
