UPDATE
  MeetingIscritti
  INNER JOIN MeetingIscrizioni ON (
    MeetingIscritti.CodiceAtleta = MeetingIscrizioni.CodiceAtleta
  )
  AND (
    MeetingIscritti.IdLocalità = MeetingIscrizioni.IdLocalità
  )
SET
  MeetingIscritti.OnLine = [MeetingIscrizioni]![Online]
WHERE
  (
    (
      (MeetingIscritti.IdLocalità) = [forms]![LocalitàDati]![IdLocalità]
    )
    AND (
      (MeetingIscrizioni.OnLine) = True
    )
  );
