SELECT
  QryRisultati.CodSocietà,
  Count(QryRisultati.CodiceAtleta) AS NumGare
FROM
  QryRisultati
WHERE
  (
    (
      (QryRisultati.IdLocalità) = [Forms]![ImpostaLocalitàmeeting]![CercaLocalità]
    )
  )
GROUP BY
  QryRisultati.CodSocietà;
