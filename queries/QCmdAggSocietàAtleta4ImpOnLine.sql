UPDATE
  MeetingAtleti
  INNER JOIN ImportaIscrizioni ON MeetingAtleti.CodiceAtleta = ImportaIscrizioni.CodiceAtleta4
SET
  MeetingAtleti.CodSocietà = [ImportaIscrizioni]![CodSocietà]
WHERE
  (
    (
      (MeetingAtleti.CodSocietà) = [Forms]![Parametri]![Fittizio]
    )
  );
