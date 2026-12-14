UPDATE
  ImportaIscrizioni
  INNER JOIN MeetingAtleti ON (
    ImportaIscrizioni.CodSocietà = MeetingAtleti.CodSocietà
  )
  AND (
    ImportaIscrizioni.Atleta4 = MeetingAtleti.Atleta
  )
  AND (
    ImportaIscrizioni.Sesso4 = MeetingAtleti.Sesso
  )
  AND (
    ImportaIscrizioni.Anno4 = MeetingAtleti.AnnoNascita
  )
SET
  ImportaIscrizioni.CodiceAtleta4 = [MeetingAtleti]![CodiceAtleta];
