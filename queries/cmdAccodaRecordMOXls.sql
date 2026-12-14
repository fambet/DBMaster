INSERT INTO TempiRecordMondiali (
  IdCategoria, Sesso, IdVasca, Gara,
  Min, Sec, Cent, TempoRecord
)
SELECT
  Rec_MondialiXls.Categoria,
  Rec_MondialiXls.Sesso,
  Rec_MondialiXls.Vasca,
  Rec_MondialiXls.Gara,
  Rec_MondialiXls.Min,
  Rec_MondialiXls.Sec,
  Rec_MondialiXls.Cent,
  Rec_MondialiXls.Tempo
FROM
  Rec_MondialiXls
  LEFT JOIN TempiRecordMondiali ON (
    Rec_MondialiXls.Categoria = TempiRecordMondiali.IdCategoria
  )
  AND (
    Rec_MondialiXls.Vasca = TempiRecordMondiali.IdVasca
  )
  AND (
    Rec_MondialiXls.Sesso = TempiRecordMondiali.Sesso
  )
  AND (
    Rec_MondialiXls.Gara = TempiRecordMondiali.Gara
  )
WHERE
  (
    (
      (
        TempiRecordMondiali.IdCategoria
      ) Is Null
    )
    AND (
      (TempiRecordMondiali.Sesso) Is Null
    )
    AND (
      (TempiRecordMondiali.IdVasca) Is Null
    )
    AND (
      (TempiRecordMondiali.Gara) Is Null
    )
  );
