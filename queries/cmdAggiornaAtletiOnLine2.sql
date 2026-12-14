UPDATE
  MeetingAtleti
  INNER JOIN ImportaIscrizioni ON (
    MeetingAtleti.Atleta = ImportaIscrizioni.Atleta
  )
  AND (
    MeetingAtleti.Sesso = ImportaIscrizioni.Sesso
  )
  AND (
    MeetingAtleti.AnnoNascita = ImportaIscrizioni.Anno
  )
  AND (
    MeetingAtleti.CodSocietà = ImportaIscrizioni.CodSocietà
  )
SET
  ImportaIscrizioni.CodiceAtleta = [MeetingAtleti]![CodiceAtleta]
WHERE
  (
    (
      (ImportaIscrizioni.CodiceAtleta) Is Null
    )
    AND (
      (MeetingAtleti.DataNascita) Is Not Null
    )
  );
