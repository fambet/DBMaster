SELECT DISTINCTROW
  QryRisultati.IdGara,
  Count(QryRisultati.CodiceAtleta) AS SqualificheU INTO SqualificheUomini
FROM
  QryRisultati
WHERE
  (
    (
      (QryRisultati.Sesso) = "M"
    )
    AND (
      (QryRisultati.EsitoGara) = 3
    )
    AND (
      (QryRisultati.CodiceSqualifica) <> 9
    )
  )
GROUP BY
  QryRisultati.IdGara;
