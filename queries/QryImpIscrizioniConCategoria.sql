SELECT
  Località.IdLocalità,
  ImportaIscrizioni2.CodiceAtleta,
  GareLocalità.IdGaraLocalità,
  GareLocalità.IdGara,
  ImportaIscrizioni2.Min,
  ImportaIscrizioni2.Sec,
  ImportaIscrizioni2.Cent,
  ImportaIscrizioni2.TempoIscrizione,
  ImportaIscrizioni2.NumeroCartellino
FROM
  ImportaIscrizioni2
  INNER JOIN (
    Località
    INNER JOIN GareLocalità ON Località.IdLocalità = GareLocalità.IdLocalità
  ) ON (
    ImportaIscrizioni2.Gara = GareLocalità.IdGara
  )
  AND (
    ImportaIscrizioni2.Sesso = GareLocalità.Sesso
  )
  AND (
    ImportaIscrizioni2.Categoria = GareLocalità.Categoria
  )
WHERE
  (
    (
      (Località.IdLocalità) = [Forms]![ImpostaLocalitàmeeting]![CercaLocalità]
    )
    AND (
      (GareLocalità.Turno) = IIf(
        IsNull(
          [Forms]![ImportaIscrizioni]![Turno]
        ),
        [GareLocalità]![Turno],
        [Forms]![ImportaIscrizioni]![Turno]
      )
    )
  );
