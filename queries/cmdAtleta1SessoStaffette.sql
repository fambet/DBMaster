UPDATE
  ImportaIscrizioni
  INNER JOIN MeetingAtleti ON (
    ImportaIscrizioni.CodSocietà = MeetingAtleti.CodSocietà
  )
  AND (
    ImportaIscrizioni.Atleta1 = MeetingAtleti.Atleta
  )
  AND (
    ImportaIscrizioni.Anno1 = MeetingAtleti.AnnoNascita
  )
SET
  ImportaIscrizioni.Sesso1 = [MeetingAtleti]![Sesso]
WHERE
  (
    (
      (ImportaIscrizioni.Sesso1) = ""
    )
  );
