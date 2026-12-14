SELECT
  [QryRisultati].[IdLocalità],
  [QryRisultati].[DescLocalità],
  [QryRisultati].[CodiceAtleta],
  Count(
    [QryRisultati].[IdGaraLocalità]
  ) AS NumPresenze
FROM
  QryRisultati
WHERE
  (
    (
      ([QryRisultati].[EsitoGara]) <> 2
    )
    And (
      ([QryRisultati].[IdGara]) Not Like "aus*"
    )
  )
GROUP BY
  [QryRisultati].[IdLocalità],
  [QryRisultati].[DescLocalità],
  [QryRisultati].[CodiceAtleta];
