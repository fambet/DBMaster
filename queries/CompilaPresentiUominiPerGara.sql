SELECT DISTINCTROW
  [QryRisultati].[IdGara],
  Count([QryRisultati].[CodiceAtleta]) AS PresentiU INTO PresentiUominiPerGara
FROM
  QryRisultati
WHERE
  (
    (
      ([QryRisultati].[Sesso]) = "M"
    )
    And (
      ([QryRisultati].[EsitoGara]) <> 2
    )
  )
GROUP BY
  [QryRisultati].[IdGara];
