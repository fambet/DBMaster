UPDATE
  GareLocalità
  INNER JOIN MeetingIscrizioni ON GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
SET
  MeetingIscrizioni.TipoCrono = [GareLocalità]![TipoCrono]
WHERE
  (
    (
      (GareLocalità.IdLocalità) = [forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
  );
