UPDATE
  GareLocalità
  INNER JOIN MeetingIscrizioni ON GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
SET
  MeetingIscrizioni.OrdinePartenza = 0,
  MeetingIscrizioni.SerieCrono = 0
WHERE
  (
    (
      (GareLocalità.IdLocalità) = [forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
  );
