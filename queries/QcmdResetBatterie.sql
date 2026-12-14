UPDATE
  GareLocalità
  INNER JOIN MeetingIscrizioni ON GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
SET
  MeetingIscrizioni.Batteria = 0
WHERE
  (
    (
      (MeetingIscrizioni.IdLocalità) = [forms]![ImpostaLocalitàmeeting]![CercaLocalità]
    )
    AND (
      (GareLocalità.Turno) = [forms]![ImpostaLocalitàMeeting]![Turno]
    )
  );
