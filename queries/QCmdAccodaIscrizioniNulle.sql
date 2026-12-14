INSERT INTO IscrizioniNulle (CodiceAtleta, IdLocalità)
SELECT
  MeetingIscritti.CodiceAtleta,
  MeetingIscritti.IdLocalità
FROM
  MeetingIscritti
  LEFT JOIN MeetingIscrizioni ON (
    MeetingIscritti.CodiceAtleta = MeetingIscrizioni.CodiceAtleta
  )
  AND (
    MeetingIscritti.IdLocalità = MeetingIscrizioni.IdLocalità
  )
WHERE
  (
    (
      (MeetingIscrizioni.CodiceAtleta) Is Null
    )
    AND (
      (MeetingIscrizioni.IdLocalità) Is Null
    )
  );
