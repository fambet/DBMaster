SELECT
  MeetingIscrizioni.IdGaraLocalità,
  MeetingIscrizioni.CodiceAtleta,
  GareLocalità.IdGara,
  MeetingAtleti.Atleta,
  MeetingAtleti.Sesso,
  MeetingAtleti.AnnoNascita,
  MeetingAtleti.CodSocietà
FROM
  GareLocalità
  INNER JOIN (
    MeetingIscrizioni
    INNER JOIN MeetingAtleti ON MeetingIscrizioni.CodiceAtleta = MeetingAtleti.CodiceAtleta
  ) ON GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
WHERE
  (
    (
      (GareLocalità.IdLocalità) = [forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
    AND (
      (MeetingIscrizioni.OnLine) = True
    )
  );
