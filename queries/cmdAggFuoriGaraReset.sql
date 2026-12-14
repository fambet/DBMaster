UPDATE
  MeetingIscrizioni
  INNER JOIN MeetingAtleti ON MeetingIscrizioni.CodiceAtleta = MeetingAtleti.CodiceAtleta
SET
  MeetingIscrizioni.GaraValida = True
WHERE
  (
    (
      (MeetingIscrizioni.IdLocalità) = [forms]![ImpostaLocalitàmeeting]![CercaLocalità]
    )
  );
