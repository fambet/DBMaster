UPDATE
  TempiRecordMondiali
  INNER JOIN Rec_MondialiXls ON (
    TempiRecordMondiali.Gara = Rec_MondialiXls.Gara
  )
  AND (
    TempiRecordMondiali.IdVasca = Rec_MondialiXls.Vasca
  )
  AND (
    TempiRecordMondiali.Sesso = Rec_MondialiXls.Sesso
  )
  AND (
    TempiRecordMondiali.IdCategoria = Rec_MondialiXls.Categoria
  )
SET
  TempiRecordMondiali.TempoRecord = [Rec_MondialiXls]![Tempo],
  TempiRecordMondiali.Min = [Rec_MondialiXls]![Min],
  TempiRecordMondiali.Sec = [Rec_MondialiXls]![Sec],
  TempiRecordMondiali.Cent = [Rec_MondialiXls]![Cent];
