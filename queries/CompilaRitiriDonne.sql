SELECT DISTINCTROW
  QryRisultati.IdGaraLocalità,
  QryRisultati.IdGara,
  Count(QryRisultati.CodiceAtleta) AS RitiriD INTO RitiriDonne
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
      (QryRisultati.Sesso) = "F"
    )
  )
GROUP BY
  QryRisultati.IdGaraLocalità,
  QryRisultati.IdGara;
