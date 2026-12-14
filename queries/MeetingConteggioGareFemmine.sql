SELECT
  QryRisultati.CodSocietà,
  QryRisultati.Turno,
  Count(QryRisultati.CodiceAtleta) AS NumGare INTO GareDonne
FROM
  QryRisultati
WHERE
  (
    (
      (QryRisultati.Sesso) = "f"
    )
  )
GROUP BY
  QryRisultati.CodSocietà,
  QryRisultati.Turno;
