UPDATE
  ImportaIscrizioni
  INNER JOIN MeetingAtleti ON (
    ImportaIscrizioni.Atleta1 = MeetingAtleti.Atleta
  )
  AND (
    ImportaIscrizioni.Sesso1 = MeetingAtleti.Sesso
  )
  AND (
    ImportaIscrizioni.Anno1 = MeetingAtleti.AnnoNascita
  )
  AND (
    ImportaIscrizioni.CodSocietà = MeetingAtleti.CodSocietà
  )
SET
  ImportaIscrizioni.CodiceAtleta1 = [MeetingAtleti]![CodiceAtleta];
