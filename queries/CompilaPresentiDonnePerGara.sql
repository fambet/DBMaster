SELECT DISTINCTROW
  [QryRisultati].[IdGara],
  Count([QryRisultati].[CodiceAtleta]) AS PresentiD INTO PresentiDonnePerGara
FROM
  QryRisultati
WHERE
  (
    (
      ([QryRisultati].[Sesso]) = "F"
    )
    And (
      ([QryRisultati].[EsitoGara]) <> 2
    )
  )
GROUP BY
  [QryRisultati].[IdGara];
