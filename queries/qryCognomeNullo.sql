SELECT
  MeetingAtleti.CodiceAtleta,
  MeetingAtleti.Atleta,
  MeetingAtleti.Cognome,
  MeetingAtleti.Nome
FROM
  MeetingAtleti
WHERE
  (
    (
      (MeetingAtleti.Cognome) Is Null
    )
  );
