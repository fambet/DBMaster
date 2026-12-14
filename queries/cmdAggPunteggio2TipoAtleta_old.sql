UPDATE
  MeetingIscrizioni
  INNER JOIN MeetingAtleti ON MeetingIscrizioni.CodiceAtleta = MeetingAtleti.CodiceAtleta
SET
  MeetingIscrizioni.Punteggio2 = 0
WHERE
  (
    (
      (MeetingIscrizioni.IdLocalità) = [forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
    AND (
      (MeetingAtleti.TipoAtleta) = [TipoAtletaImp]
    )
  );
