INSERT INTO ClassificaSocietà (
  IdLocalità, CodSocietà, IdFascia,
  Punteggio, Oro, Argento, Bronzo, Piazzamento
)
SELECT
  QryRisultatiSocietàSenzaStaffette.IdLocalità,
  QryRisultatiSocietàSenzaStaffette.CodSocietà,
  Società.IdFascia,
  Sum(
    QryRisultatiSocietàSenzaStaffette.Punteggio
  ) AS SommaDiPunteggio,
  Sum(
    QryRisultatiSocietàSenzaStaffette.Oro
  ) AS SommaDiOro,
  Sum(
    QryRisultatiSocietàSenzaStaffette.Argento
  ) AS SommaDiArgento,
  Sum(
    QryRisultatiSocietàSenzaStaffette.Bronzo
  ) AS SommaDiBronzo,
  Max(0) AS Piazzamento
FROM
  QryRisultatiSocietàSenzaStaffette
  INNER JOIN Società ON QryRisultatiSocietàSenzaStaffette.CodSocietà = Società.CodSocietà
WHERE
  (
    (
      (
        QryRisultatiSocietàSenzaStaffette.Turno
      ) <= [TurnoImp]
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
  QryRisultatiSocietàSenzaStaffette.IdLocalità,
  QryRisultatiSocietàSenzaStaffette.CodSocietà,
  Società.IdFascia;
