UPDATE
  MeetingAtleti
  INNER JOIN ImportaIscrizioni ON MeetingAtleti.CodiceAtleta = ImportaIscrizioni.CodiceAtleta
SET
  ImportaIscrizioni.Atleta = [MeetingAtleti]![Atleta],
  ImportaIscrizioni.Cognome = [MeetingAtleti]![cognome],
  ImportaIscrizioni.Nome = [MeetingAtleti]![nome],
  ImportaIscrizioni.Anno = [MeetingAtleti]![annonascita]
WHERE
  (
    (
      (MeetingAtleti.DataNascita) Is Not Null
    )
  );
