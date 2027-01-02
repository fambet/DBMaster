SELECT DISTINCTROW
  QryRisultati.IdGara,
  Count(QryRisultati.CodiceAtleta) AS SqualificheD INTO SqualificheDonne
FROM
  QryRisultati
WHERE
  (
    (
      (QryRisultati.Sesso) = "F"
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
