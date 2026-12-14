SELECT DISTINCTROW
  QryRisultati.IdGaraLocalità,
  QryRisultati.IdGara,
  Count(QryRisultati.CodiceAtleta) AS RitiriU INTO RitiriUomini
FROM
  QryRisultati
WHERE
  (
    (
      (QryRisultati.EsitoGara) = 4
    )
    AND (
      (QryRisultati.Sesso) = "M"
    )
  )
GROUP BY
  QryRisultati.IdGaraLocalità,
  QryRisultati.IdGara;
