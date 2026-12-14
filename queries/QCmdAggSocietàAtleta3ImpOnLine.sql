UPDATE
  MeetingAtleti
  INNER JOIN ImportaIscrizioni ON MeetingAtleti.CodiceAtleta = ImportaIscrizioni.CodiceAtleta3
SET
  MeetingAtleti.CodSocietà = [ImportaIscrizioni]![CodSocietà]
WHERE
  (
    (
      (MeetingAtleti.CodSocietà) = [Forms]![Parametri]![Fittizio]
    )
  );
