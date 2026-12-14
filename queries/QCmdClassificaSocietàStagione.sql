INSERT INTO ClassificaStagionale (
  CodSocietà, Società, IdFascia, Punteggio,
  Oro, Argento, Bronzo, Piazzamento
)
SELECT
  QryRisultatiSocietà.CodSocietà,
  QryRisultatiSocietà.Società,
  0 AS IdFascia,
  Sum(QryRisultatiSocietà.PuntiTab) AS Punteggio,
  Sum(QryRisultatiSocietà.Oro) AS SommaDiOro,
  Sum(QryRisultatiSocietà.Argento) AS SommaDiArgento,
  Sum(QryRisultatiSocietà.Bronzo) AS SommaDiBronzo,
  Max(0) AS Piazzamento
FROM
  QryRisultatiSocietà
  INNER JOIN Società ON QryRisultatiSocietà.CodSocietà = Società.CodSocietà
WHERE
  (
    (
      (Società.Regione) = IIf(
        DLookUp("Regione", "ParametriLoc") = "ITA",
        [Società]![Regione],
        DLookUp("Regione", "ParametriLoc")
      )
    )
  )
GROUP BY
  QryRisultatiSocietà.CodSocietà,
  QryRisultatiSocietà.Società,
  0
ORDER BY
  Sum(QryRisultatiSocietà.PuntiTab) DESC;
