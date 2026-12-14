SELECT
  MeetingAtleti.CodiceAtleta,
  MeetingIscrizioni.IdLocalità
FROM
  MeetingIscrizioni
  INNER JOIN MeetingAtleti ON MeetingIscrizioni.CodiceAtleta = MeetingAtleti.CodiceAtleta
WHERE
  (
    (
      (MeetingIscrizioni.EsitoGara) = 1
    )
  )
GROUP BY
  MeetingAtleti.CodiceAtleta,
  MeetingIscrizioni.IdLocalità;
