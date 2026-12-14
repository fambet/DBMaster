UPDATE
  MeetingIscrizioni
SET
  MeetingIscrizioni.TempoGara = [MeetingIscrizioni]![OreG] * 3600 + [MeetingIscrizioni]![MinG] * 60 + [MeetingIscrizioni]![SecG] + [MeetingIscrizioni]![Centg] / 100
WHERE
  (
    (
      (MeetingIscrizioni.IdLocalità) = [forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
  );
