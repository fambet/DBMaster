SELECT
  MeetingIscritti.IdLocalità,
  MeetingIscritti.CodiceAtleta
FROM
  MeetingIscritti
  INNER JOIN MeetingIscrizioni ON (
    MeetingIscritti.CodiceAtleta = MeetingIscrizioni.CodiceAtleta
  )
  AND (
    MeetingIscritti.IdLocalità = MeetingIscrizioni.IdLocalità
  )
WHERE
  (
    (
      (MeetingIscrizioni.EsitoGara) <> 2
    )
  )
GROUP BY
  MeetingIscritti.IdLocalità,
  MeetingIscritti.CodiceAtleta;
