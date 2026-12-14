SELECT DISTINCT
  QryRisultati3_Bis.CodSocietà,
  Count(QryRisultati3_Bis.CodiceAtleta) AS NumAtleti INTO AtletiMaschiTot
FROM
  QryRisultati3_Bis
WHERE
  (
    (
      (QryRisultati3_Bis.Sesso) = "M"
    )
  )
GROUP BY
  QryRisultati3_Bis.CodSocietà;
