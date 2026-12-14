UPDATE
  ImportaIscrizioni
  INNER JOIN MeetingAtleti ON (
    ImportaIscrizioni.CodSocietà = MeetingAtleti.CodSocietà
  )
  AND (
    ImportaIscrizioni.Atleta3 = MeetingAtleti.Atleta
  )
  AND (
    ImportaIscrizioni.Sesso3 = MeetingAtleti.Sesso
  )
  AND (
    ImportaIscrizioni.Anno3 = MeetingAtleti.AnnoNascita
  )
SET
  ImportaIscrizioni.CodiceAtleta3 = [MeetingAtleti]![CodiceAtleta];
