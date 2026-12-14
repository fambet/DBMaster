SELECT DISTINCTROW
  [QryRisultati].[IdGara],
  Count([QryRisultati].[CodiceAtleta]) AS IscrittiD INTO IscrittiDonnePerGara
FROM
  QryRisultati
WHERE
  (
    (
      ([QryRisultati].[Sesso]) = "F"
    )
  )
GROUP BY
  [QryRisultati].[IdGara];
