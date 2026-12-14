INSERT INTO ClassificaSocietà (
  IdLocalità, CodSocietà, IdFascia,
  Punteggio, Oro, Argento, Bronzo, Piazzamento,
  TipoAtleti
)
SELECT
  QryRisultatiSocietà.IdLocalità,
  QryRisultatiSocietà.CodSocietà,
  Società.IdFascia,
  Sum(QryRisultatiSocietà.Punteggio) AS SommaDiPunteggio,
  Sum(QryRisultatiSocietà.Oro) AS SommaDiOro,
  Sum(QryRisultatiSocietà.Argento) AS SommaDiArgento,
  Sum(QryRisultatiSocietà.Bronzo) AS SommaDiBronzo,
  Max(0) AS Piazzamento,
  QryRisultatiSocietà.TipoAtleti
FROM
  QryRisultatiSocietà
  INNER JOIN Società ON QryRisultatiSocietà.CodSocietà = Società.CodSocietà
WHERE
  (
    (
      (QryRisultatiSocietà.Turno) <= CInt([TurnoImp])
    )
    AND (
      (Società.Regione) = IIf(
        [Forms]![LocalitàDati]![TipoCampionato] <= 2,
        IIf(
          DLookUp("Regione", "ParametriLoc") = "ITA",
          [Società]![Regione],
          DLookUp("Regione", "ParametriLoc")
        ),
        [Società]![Regione]
      )
    )
  )
GROUP BY
  QryRisultatiSocietà.IdLocalità,
  QryRisultatiSocietà.CodSocietà,
  Società.IdFascia,
  QryRisultatiSocietà.TipoAtleti;
