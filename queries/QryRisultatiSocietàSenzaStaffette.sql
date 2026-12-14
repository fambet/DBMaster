SELECT
  [QryRisultati].[IdLocalità],
  [QryRisultati].[CodSocietà],
  [QryRisultati].[Società],
  [QryRisultati].[Categoria],
  [QryRisultati].[Punteggio],
  [QryRisultati].[Turno],
  IIf(
    [QryRisultati].[Piazzamento] = 1,
    1, 0
  ) AS Oro,
  IIf(
    [QryRisultati].[Piazzamento] = 2,
    1, 0
  ) AS Argento,
  IIf(
    [QryRisultati].[Piazzamento] = 3,
    1, 0
  ) AS Bronzo
FROM
  QryRisultati
WHERE
  (
    (
      ([QryRisultati].[EsitoGara]) = 1
    )
  );
