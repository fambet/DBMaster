UPDATE
  ImportaIscrizioni
  INNER JOIN MeetingAtleti ON (
    ImportaIscrizioni.CodSocietà = MeetingAtleti.CodSocietà
  )
  AND (
    ImportaIscrizioni.Atleta4 = MeetingAtleti.Atleta
  )
  AND (
    ImportaIscrizioni.Anno4 = MeetingAtleti.AnnoNascita
  )
SET
  ImportaIscrizioni.Sesso4 = [MeetingAtleti]![Sesso]
WHERE
  (
    (
      (ImportaIscrizioni.Sesso4) = ""
    )
  );
