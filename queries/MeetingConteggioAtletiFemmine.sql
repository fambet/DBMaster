SELECT DISTINCT
  QryRisultati3.CodSocietà,
  QryRisultati3.Turno,
  Count(QryRisultati3.CodiceAtleta) AS NumAtleti INTO AtletiFemmine
FROM
  QryRisultati3
WHERE
  (
    (
      (QryRisultati3.Sesso) = "F"
    )
  )
GROUP BY
  QryRisultati3.CodSocietà,
  QryRisultati3.Turno;
