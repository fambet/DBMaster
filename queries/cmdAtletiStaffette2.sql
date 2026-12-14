UPDATE
  ImportaIscrizioni
  INNER JOIN MeetingAtleti ON (
    ImportaIscrizioni.CodSocietà = MeetingAtleti.CodSocietà
  )
  AND (
    ImportaIscrizioni.Atleta2 = MeetingAtleti.Atleta
  )
  AND (
    ImportaIscrizioni.Sesso2 = MeetingAtleti.Sesso
  )
  AND (
    ImportaIscrizioni.Anno2 = MeetingAtleti.AnnoNascita
  )
SET
  ImportaIscrizioni.CodiceAtleta2 = [MeetingAtleti]![CodiceAtleta];
