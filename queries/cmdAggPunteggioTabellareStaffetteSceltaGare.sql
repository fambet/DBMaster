UPDATE
  (
    GareLocalità
    INNER JOIN (
      Staffette
      INNER JOIN TempoBaseStaffette ON (
        Staffette.CategoriaStaffetta = TempoBaseStaffette.IdCategoria
      )
      AND (
        Staffette.Sesso = TempoBaseStaffette.Sesso
      )
    ) ON (
      GareLocalità.IdGara = TempoBaseStaffette.Gara
    )
    AND (
      GareLocalità.IdVasca = TempoBaseStaffette.IdVasca
    )
    AND (
      GareLocalità.IdGaraLocalità = Staffette.IdGaraLocalità
    )
  )
  INNER JOIN StampaRisultati ON GareLocalità.IdGaraLocalità = StampaRisultati.IdGaraLocalità
SET
  Staffette.Punteggio = IIf(
    [Forms]![LocalitàDati]![TipoPunteggio] = 1,
    IIf(
      [FlagPunteggio] = -1,
      IIf(
        [Forms]![LocalitàDati]![StaffettePuntiTabDoppi] = -1,
        2 * Round(
          [TempoBase] / [tempostaffetta] * 1000,
          2
        ),
        Round(
          [TempoBase] / [tempostaffetta] * 1000,
          2
        )
      ),
      0
    ),
    [Staffette]![Punteggio]
  ),
  Staffette.PuntiTab = Round(
    [TempoBase] / [tempostaffetta] * 1000,
    2
  )
WHERE
  (
    (
      (Staffette.TempoStaffetta) > 0
    )
    AND (
      (GareLocalità.IdLocalità) = [forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
  );
