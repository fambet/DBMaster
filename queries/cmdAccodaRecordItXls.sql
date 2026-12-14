INSERT INTO TempiRecordIt (
  IdCategoria, Sesso, IdVasca, Gara,
  Min, Sec, Cent, TipoRecord
)
SELECT
  Rec_ItalianiXls.Categoria,
  Rec_ItalianiXls.Sesso,
  Rec_ItalianiXls.Vasca,
  Rec_ItalianiXls.Gara,
  Rec_ItalianiXls.Min,
  Rec_ItalianiXls.Sec,
  Rec_ItalianiXls.Cent,
  Rec_ItalianiXls.Tempo
FROM
  Rec_ItalianiXls
  LEFT JOIN TempiRecordIt ON (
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
WHERE
  (
    (
      (TempiRecordIt.IdCategoria) Is Null
    )
    AND (
      (TempiRecordIt.Sesso) Is Null
    )
    AND (
      (TempiRecordIt.IdVasca) Is Null
    )
    AND (
      (TempiRecordIt.Gara) Is Null
    )
  );
