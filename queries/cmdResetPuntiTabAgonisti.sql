UPDATE
  MeetingIscrizioni
  INNER JOIN MeetingAtleti ON MeetingIscrizioni.CodiceAtleta = MeetingAtleti.CodiceAtleta
SET
  MeetingIscrizioni.PuntiTab = 0
WHERE
  (
    (
      (MeetingAtleti.TipoAtleta) = "A"
    )
    AND (
      (MeetingIscrizioni.IdLocalità) = [forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
  );
