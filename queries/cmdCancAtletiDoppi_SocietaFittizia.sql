DELETE DISTINCTROW MeetingAtleti.*,
MeetingAtleti.Atleta,
MeetingAtleti.CodSocietà
FROM
  MeetingAtleti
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
    AND (
      (MeetingAtleti.CodSocietà) = "000000"
    )
  );
