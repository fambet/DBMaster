SELECT DISTINCTROW
  QryRisultati.IdGara,
  Count(QryRisultati.CodiceAtleta) AS IscrittiU INTO IscrittiUominiPerGara
FROM
  QryRisultati
WHERE
  (
    (
      (QryRisultati.Sesso) = "M"
    )
  )
GROUP BY
  QryRisultati.IdGara;
