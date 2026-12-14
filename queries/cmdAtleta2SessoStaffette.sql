UPDATE
  ImportaIscrizioni
  INNER JOIN MeetingAtleti ON (
    ImportaIscrizioni.CodSocietà = MeetingAtleti.CodSocietà
  )
  AND (
    ImportaIscrizioni.Atleta2 = MeetingAtleti.Atleta
  )
  AND (
    ImportaIscrizioni.Anno2 = MeetingAtleti.AnnoNascita
  )
SET
  ImportaIscrizioni.Sesso2 = [MeetingAtleti]![Sesso]
WHERE
  (
    (
      (ImportaIscrizioni.Sesso2) = ""
    )
  );
