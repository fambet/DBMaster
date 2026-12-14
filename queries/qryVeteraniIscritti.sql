SELECT
  MeetingAtleti.Atleta,
  Società.Società
FROM
  (
    MeetingAtleti
    INNER JOIN MeetingIscritti ON MeetingAtleti.CodiceAtleta = MeetingIscritti.CodiceAtleta
  )
  INNER JOIN Società ON MeetingAtleti.CodSocietà = Società.CodSocietà
WHERE
  (
    (
      (MeetingIscritti.IdLocalità) = 7
    )
    AND (
      (MeetingAtleti.Veterano) = True
    )
  )
ORDER BY
  MeetingAtleti.Atleta;
