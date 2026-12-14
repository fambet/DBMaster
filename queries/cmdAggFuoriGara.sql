UPDATE
  MeetingIscrizioni
  INNER JOIN MeetingAtleti ON MeetingIscrizioni.CodiceAtleta = MeetingAtleti.CodiceAtleta
SET
  MeetingIscrizioni.GaraValida = False,
  MeetingIscrizioni.Punteggio = 0
WHERE
  (
    (
      (MeetingAtleti.AnnoNascita) >= [Forms]![LocalitàDati]![AnnoFuoriGara]
    )
    AND (
      (MeetingIscrizioni.IdLocalità) = [forms]![ImpostaLocalitàmeeting]![CercaLocalità]
    )
    AND (
      (MeetingAtleti.TipoAtleta) = "m"
    )
  );
