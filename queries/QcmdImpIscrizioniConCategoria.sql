INSERT INTO MeetingIscrizioni (
  IdLocalità, CodiceAtleta, IdGaraLocalità,
  Min, Sec, Cent, OreG, MinG, SecG, CentG,
  TempoGara, EsitoGara, Piazzamento,
  Punteggio, GaraAustraliana, PuntiTab,
  GaraValida, TempoIscrizione, SessoGaraPFin,
  NumeroCartellino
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
  ImportaIscrizioni2.EsitoGara,
  ImportaIscrizioni2.Piazzamento,
  ImportaIscrizioni2.Punteggio,
  ImportaIscrizioni2.GaraAustraliana,
  ImportaIscrizioni2.PuntiTab,
  ImportaIscrizioni2.GaraValida,
  ImportaIscrizioni2.TempoIscrizione,
  ImportaIscrizioni2.SessoGaraPFin,
  ImportaIscrizioni2.NumeroCartellino
FROM
  LocalitàTurni
  INNER JOIN (
    ImportaIscrizioni2
    INNER JOIN (
      Località
      INNER JOIN GareLocalità ON Località.IdLocalità = GareLocalità.IdLocalità
    ) ON (
      ImportaIscrizioni2.Categoria = GareLocalità.Categoria
    )
    AND (
      ImportaIscrizioni2.Gara = GareLocalità.IdGara
    )
    AND (
      ImportaIscrizioni2.Sesso = GareLocalità.Sesso
    )
  ) ON (
    LocalitàTurni.Turno = GareLocalità.Turno
  )
  AND (
    LocalitàTurni.IdLocalità = GareLocalità.IdLocalità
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
      (GareLocalità.Livello) <> "f"
    )
  );
