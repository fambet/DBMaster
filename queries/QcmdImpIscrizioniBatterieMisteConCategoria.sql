INSERT INTO MeetingIscrizioni (
  IdLocalità, CodiceAtleta, IdGaraLocalità,
  Min, Sec, Cent, OreG, MinG, SecG, CentG,
  TempoGara, Piazzamento, Punteggio,
  EsitoGara, GaraAustraliana, PuntiTab,
  GaraValida, TempoIscrizione, NumeroCartellino
)
SELECT
  Località.IdLocalità,
  ImportaIscrizioni2.CodiceAtleta,
  GareLocalità.IdGaraLocalità,
  ImportaIscrizioni2.Min,
  ImportaIscrizioni2.Sec,
  ImportaIscrizioni2.Cent,
  ImportaIscrizioni2.OreG,
  ImportaIscrizioni2.MinG,
  ImportaIscrizioni2.SecG,
  ImportaIscrizioni2.CentG,
  ImportaIscrizioni2.TempoGara,
  ImportaIscrizioni2.Piazzamento,
  ImportaIscrizioni2.Punteggio,
  ImportaIscrizioni2.EsitoGara,
  ImportaIscrizioni2.GaraAustraliana,
  ImportaIscrizioni2.PuntiTab,
  ImportaIscrizioni2.GaraValida,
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
    AND (
      (GareLocalità.Sesso) = "z"
    )
    AND (
      (GareLocalità.Livello) <> "f"
    )
  );
