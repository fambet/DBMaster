UPDATE
  ImportaIscrizioni
  INNER JOIN MeetingAtleti ON (
    ImportaIscrizioni.CodSocietà = MeetingAtleti.CodSocietà
  )
  AND (
    ImportaIscrizioni.Atleta3 = MeetingAtleti.Atleta
  )
  AND (
    ImportaIscrizioni.Anno3 = MeetingAtleti.AnnoNascita
  )
SET
  ImportaIscrizioni.Sesso3 = [MeetingAtleti]![Sesso]
WHERE
  (
    (
      (ImportaIscrizioni.Sesso3) = ""
    )
  );
