SELECT DISTINCTROW
  QryRisultati.IdGaraLocalità,
  QryRisultati.IdGara,
  Count(QryRisultati.CodiceAtleta) AS RitiriD INTO RitiriDonne
FROM
  QryRisultati
WHERE
  (
    (
      (QryRisultati.EsitoGara) = 4
    )
    AND (
      (QryRisultati.Sesso) = "F"
    )
  )
GROUP BY
  QryRisultati.IdGaraLocalità,
  QryRisultati.IdGara;
