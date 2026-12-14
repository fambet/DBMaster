UPDATE
  (
    (
      (
        GareLocalità
        INNER JOIN CoefficientiStaffette ON GareLocalità.IdGaraLocalità = CoefficientiStaffette.IdgaraLocalità
      )
      INNER JOIN Staffette ON (
        CoefficientiStaffette.Categoria = Staffette.CategoriaStaffetta
      )
      AND (
        CoefficientiStaffette.Sesso = Staffette.Sesso
      )
      AND (
        GareLocalità.IdGaraLocalità = Staffette.IdGaraLocalità
      )
    )
    INNER JOIN StampaRisultati ON GareLocalità.IdGaraLocalità = StampaRisultati.IdGaraLocalità
  )
  INNER JOIN DescCategorie ON Staffette.CategoriaStaffetta = DescCategorie.Categoria
SET
  Staffette.Punteggio = roundcc(
    [Staffette]![Punteggio] * [CoefficientiStaffette]![Coefficiente2]
  ),
  Staffette.Punteggio2 = roundcc(
    [Staffette]![Punteggio2] * [CoefficientiStaffette]![Coefficiente2]
  )
WHERE
  (
    (
      (GareLocalità.IdLocalità) = [Forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
    AND (
      (Staffette.TempoStaffetta) > 0
    )
    AND (
      (DescCategorie.TipoAtleta) = "A"
    )
  );
