INSERT INTO TempirecordEu (
  IdCategoria, Sesso, IdVasca, Gara,
  Min, Sec, Cent, TempoRecord
)
SELECT
  Rec_EuropeiXls.Categoria,
  Rec_EuropeiXls.Sesso,
  Rec_EuropeiXls.Vasca,
  Rec_EuropeiXls.Gara,
  Rec_EuropeiXls.Min,
  Rec_EuropeiXls.Sec,
  Rec_EuropeiXls.Cent,
  Rec_EuropeiXls.Tempo
FROM
  Rec_EuropeiXls
  LEFT JOIN TempirecordEu ON (
    Rec_EuropeiXls.Gara = TempirecordEu.Gara
  )
  AND (
    Rec_EuropeiXls.Vasca = TempirecordEu.IdVasca
  )
  AND (
    Rec_EuropeiXls.Sesso = TempirecordEu.Sesso
  )
  AND (
    Rec_EuropeiXls.Categoria = TempirecordEu.IdCategoria
  )
WHERE
  (
    (
      (TempirecordEu.IdCategoria) Is Null
    )
    AND (
      (TempirecordEu.Sesso) Is Null
    )
    AND (
      (TempirecordEu.IdVasca) Is Null
    )
    AND (
      (TempirecordEu.Gara) Is Null
    )
  );
