UPDATE
  MeetingIscrizioni
  INNER JOIN StampaRisultati ON MeetingIscrizioni.IdGaraLocalità = StampaRisultati.IdGaraLocalità
SET
  MeetingIscrizioni.Punteggio = IIf(
    [Forms]![LocalitàDati]![TipoPunteggio] = 2,
    0, [MeetingIscrizioni]![Punteggio]
  )
WHERE
  (
    (
      (MeetingIscrizioni.IdLocalità) = [forms]![LocalitàDati]![IdLocalità]
    )
  );
