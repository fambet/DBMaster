UPDATE
  Società
  INNER JOIN MeetingAtleti ON Società.CodSocietà = MeetingAtleti.CodSocietà
SET
  MeetingAtleti.CodiceRegione = [Società]![Regione]
WHERE
  (
    (
      (MeetingAtleti.CodiceAtleta) <> "000000"
    )
    AND (
      (Società.CodSocietà) <> "000000"
    )
  );
