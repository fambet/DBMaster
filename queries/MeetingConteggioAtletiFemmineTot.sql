SELECT DISTINCT
  QryRisultati3_Bis.CodSocietà,
  Count(QryRisultati3_Bis.CodiceAtleta) AS NumAtleti INTO AtletiFemmineTot
FROM
  QryRisultati3_Bis
WHERE
  (
    (
      (QryRisultati3_Bis.Sesso) = "F"
    )
  )
GROUP BY
  QryRisultati3_Bis.CodSocietà;
