SELECT DISTINCTROW
  QryRisultati.IdGaraLocalità,
  QryRisultati.IdGara,
  Count(QryRisultati.CodiceAtleta) AS RitiriU INTO RitiriUomini
FROM
  QryRisultati
WHERE
  (
    (
      (QryRisultati.EsitoGara) = 3
    )
    AND (
      (QryRisultati.CodiceSqualifica) = 9
    )
    AND (
      (QryRisultati.Sesso) = "M"
    )
  )
GROUP BY
  QryRisultati.IdGaraLocalità,
  QryRisultati.IdGara;
