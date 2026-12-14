INSERT INTO MedaglieClassificaSocieta (
  IdLocalità, CodSocietà, Oro, Argento,
  Bronzo
)
SELECT
  QryRisultatiSocietà.IdLocalità,
  QryRisultatiSocietà.CodSocietà,
  Sum(QryRisultatiSocietà.Oro) AS Oro,
  Sum(QryRisultatiSocietà.Argento) AS Argento,
  Sum(QryRisultatiSocietà.Bronzo) AS Bronzo
FROM
  QryRisultatiSocietà
  INNER JOIN Società ON QryRisultatiSocietà.CodSocietà = Società.CodSocietà
WHERE
  (
    (
      (QryRisultatiSocietà.Turno) <= CInt([TurnoImp])
    )
  )
GROUP BY
  QryRisultatiSocietà.IdLocalità,
  QryRisultatiSocietà.CodSocietà;
