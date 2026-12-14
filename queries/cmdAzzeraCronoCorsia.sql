UPDATE
  GareLocalità
  INNER JOIN MeetingIscrizioni ON GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
SET
  MeetingIscrizioni.Batteria = 0,
  MeetingIscrizioni.Serie = 0,
  MeetingIscrizioni.SerieCrono = 0,
  MeetingIscrizioni.Corsia = 98,
  MeetingIscrizioni.OrdinePartenza = 0,
  MeetingIscrizioni.Riserva = False,
  MeetingIscrizioni.AssegnaCorsia = False
WHERE
  (
    (
      (MeetingIscrizioni.IdLocalità) = [forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
    AND (
      (MeetingIscrizioni.EsitoGara) <> 1
    )
    AND (
      (GareLocalità.Turno) >= [Forms]![Inizio]![Parametro1]
    )
  );
