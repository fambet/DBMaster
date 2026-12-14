DELETE DISTINCTROW MeetingIscrizioni.*,
MeetingIscrizioni.IdLocalità
FROM
  MeetingIscrizioni
WHERE
  (
    (
      (MeetingIscrizioni.IdLocalità) = [Forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
  );
