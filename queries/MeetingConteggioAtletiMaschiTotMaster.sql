SELECT DISTINCT
  QryRisultati3_Bis.CodSocietà,
  Count(QryRisultati3_Bis.CodiceAtleta) AS NumAtleti INTO AtletiMaschiTotMaster
FROM
  QryRisultati3_Bis
WHERE
  (
    (
      (QryRisultati3_Bis.Sesso) = "M"
    )
    AND (
      (QryRisultati3_Bis.TipoAtleta) = "master"
    )
  )
GROUP BY
  QryRisultati3_Bis.CodSocietà;
