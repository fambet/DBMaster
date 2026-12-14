UPDATE
  (
    (
      (
        MeetingIscrizioni
        INNER JOIN MeetingAtleti ON MeetingIscrizioni.CodiceAtleta = MeetingAtleti.CodiceAtleta
      )
      INNER JOIN Categorie ON (
        MeetingAtleti.AnnoNascita = Categorie.AnnoNascita
      )
      AND (
        Categorie.TipoAtleta = MeetingAtleti.TipoAtleta
      )
      AND (
        Categorie.Sesso = MeetingAtleti.Sesso
      )
    )
    INNER JOIN (
      GareLocalità
      INNER JOIN TempoBase ON (
        GareLocalità.IdGara = TempoBase.Gara
      )
      AND (
        GareLocalità.IdVasca = TempoBase.IdVasca
      )
      AND (
        GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
      )
    ) ON (
      Categorie.Categoria = TempoBase.IdCategoria
    )
    AND (
      Categorie.Sesso = TempoBase.Sesso
    )
  )
  INNER JOIN StampaRisultati ON GareLocalità.IdGaraLocalità = StampaRisultati.IdGaraLocalità
SET
  MeetingIscrizioni.Punteggio = IIf(
    [Forms]![LocalitàDati]![TipoPunteggio] = 1,
    IIf(
      [FlagPunti] = True,
      IIf(
        [TempoBase] > 0,
        IIf(
          [GareLocalità]![TipoCrono] = "A",
          Round([TempoBase] / [tempogara] * 1000, 2),
          Round(
            [TempoBase] /([tempogara] + 0.2) * 1000,
            2
          )
        ),
        1000
      ),
      0
    ),
    [MeetingIscrizioni]![Punteggio]
  ),
  MeetingIscrizioni.PuntiTab = IIf(
    [TempoBase] > 0,
    IIf(
      [GareLocalità]![TipoCrono] = "A",
      Round([TempoBase] / [tempogara] * 1000, 2),
      Round(
        [TempoBase] /([tempogara] + 0.2) * 1000,
        2
      )
    ),
    1000
  )
WHERE
  (
    (
      (MeetingIscrizioni.TempoGara) > 0
    )
    AND (
      (GareLocalità.IdLocalità) = [forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
    AND (
      (MeetingIscrizioni.EsitoGara) = 1
    )
  );
