SELECT
  [QryRisultati].[IdLocalità],
  [QryRisultati].[DescLocalità],
  [QryRisultati].[CodiceAtleta],
  Count(
    [QryRisultati].[IdGaraLocalità]
  ) AS NumIscrizioni
FROM
  QryRisultati
WHERE
  (
    (
      ([QryRisultati].[IdGara]) Not Like "aus*"
    )
  )
GROUP BY
  [QryRisultati].[IdLocalità],
  [QryRisultati].[DescLocalità],
  [QryRisultati].[CodiceAtleta];
