SELECT
  [Località].[IdLocalità],
  [ImportaIscrizioni2].[CodiceAtleta],
  [GareLocalità].[IdGaraLocalità],
  [ImportaIscrizioni2].[Min],
  [ImportaIscrizioni2].[Sec],
  [ImportaIscrizioni2].[Cent],
  [ImportaIscrizioni2].[OreG],
  [ImportaIscrizioni2].[MinG],
  [ImportaIscrizioni2].[SecG],
  [ImportaIscrizioni2].[CentG],
  [ImportaIscrizioni2].[TempoGara],
  [ImportaIscrizioni2].[Piazzamento],
  [ImportaIscrizioni2].[Punteggio],
  [ImportaIscrizioni2].[EsitoGara],
  [ImportaIscrizioni2].[GaraAustraliana],
  [ImportaIscrizioni2].[PuntiTab],
  [ImportaIscrizioni2].[GaraValida],
  [ImportaIscrizioni2].[TempoIscrizione]
FROM
  ImportaIscrizioni2
  INNER JOIN (
    Località
    INNER JOIN GareLocalità ON [Località].[IdLocalità] = [GareLocalità].[IdLocalità]
  ) ON (
    [ImportaIscrizioni2].[Sesso] = [GareLocalità].[Sesso]
  )
  AND (
    [ImportaIscrizioni2].[Gara] = [GareLocalità].[IdGara]
  )
WHERE
  (
    (
      ([Località].[IdLocalità]) = [Forms]![ImpostaLocalitàmeeting]![CercaLocalità]
    )
    And (
      ([GareLocalità].[Turno]) = IIf(
        IsNull(
          [Forms]![ImportaIscrizioni]![Turno]
        ),
        [GareLocalità]![Turno],
        [Forms]![ImportaIscrizioni]![Turno]
      )
    )
  );
