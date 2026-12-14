UPDATE
  MeetingIscrizioni
  INNER JOIN TempiGara ON [MeetingIscrizioni].[Registrazione] = [TempiGara].[Registrazione]
SET
  MeetingIscrizioni.OreG = 0,
  MeetingIscrizioni.MinG = 0,
  MeetingIscrizioni.SecG = 0,
  MeetingIscrizioni.CentG = 0,
  MeetingIscrizioni.TempoGara = 0,
  MeetingIscrizioni.EsitoGara = 2,
  MeetingIscrizioni.Punteggio = 0,
  MeetingIscrizioni.Piazzamento = 0
WHERE
  (
    (
      (
        [MeetingIscrizioni].[IdLocalità]
      ) = [forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
  );
