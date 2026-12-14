UPDATE
  MeetingIscrizioni
SET
  MeetingIscrizioni.SerieCrono = 0,
  MeetingIscrizioni.ProgressivoCronologico = 0,
  MeetingIscrizioni.Corsia = 0
WHERE
  (
    (
      (MeetingIscrizioni.IdLocalità) = [forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
    AND (
      (MeetingIscrizioni.EsitoGara) <> 1
    )
  );
