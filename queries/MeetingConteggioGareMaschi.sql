SELECT
  QryRisultati.CodSocietà,
  QryRisultati.Turno,
  Count(QryRisultati.CodiceAtleta) AS NumGare INTO GareUomini
FROM
  QryRisultati
WHERE
  (
    (
      (QryRisultati.Sesso) = "M"
    )
  )
GROUP BY
  QryRisultati.CodSocietà,
  QryRisultati.Turno;
