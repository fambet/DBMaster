SELECT
  meetingatleti.Atleta,
  meetingatleti.Sesso,
  meetingatleti.AnnoNascita
FROM
  meetingatleti
GROUP BY
  meetingatleti.Atleta,
  meetingatleti.Sesso,
  meetingatleti.AnnoNascita
HAVING
  (
    (
      (
        Count(meetingatleti.IdAtleta)
      ) > 1
    )
  );
