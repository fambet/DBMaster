UPDATE
  MeetingIscrizioni
SET
  MeetingIscrizioni.Primato = 0
WHERE
  (
    (
      (MeetingIscrizioni.IdLocalità) = [Forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
  );
