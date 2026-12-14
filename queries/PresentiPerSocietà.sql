SELECT DISTINCT
  [QryRisultati].[CodSocietà],
  [QryRisultati].[CodiceAtleta],
  [QryRisultati].[Sesso]
FROM
  QryRisultati
WHERE
  (
    (
      ([QryRisultati].[EsitoGara]) <> 2
    )
  );
