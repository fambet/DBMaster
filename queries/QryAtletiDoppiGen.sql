SELECT DISTINCTROW
  MeetingAtleti.Atleta,
  MeetingAtleti.DataNascita,
  MeetingAtleti.Sesso,
  MeetingAtleti.AnnoNascita,
  MeetingAtleti.CodiceAtleta,
  Società.Società
FROM
  Società
  INNER JOIN MeetingAtleti ON Società.CodSocietà = MeetingAtleti.CodSocietà
WHERE
  (
    (
      (MeetingAtleti.Atleta) In (
        SELECT
          [Atleta]
        FROM
          [MeetingAtleti] As Tmp
        GROUP BY
          [Atleta],
          [Sesso],
          [AnnoNascita]
        HAVING
          Count(*) > 1
          And [Sesso] = [MeetingAtleti].[Sesso]
          And [AnnoNascita] = [MeetingAtleti].[AnnoNascita]
      )
    )
  )
ORDER BY
  MeetingAtleti.Atleta,
  MeetingAtleti.DataNascita,
  MeetingAtleti.Sesso,
  MeetingAtleti.AnnoNascita;
