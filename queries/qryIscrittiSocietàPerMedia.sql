SELECT
  MeetingAtleti.CodSocietà,
  Count(MeetingIscrizioni.CodiceAtleta) AS GareDisputate
FROM
  MeetingIscrizioni
  INNER JOIN MeetingAtleti ON MeetingIscrizioni.CodiceAtleta = MeetingAtleti.CodiceAtleta
WHERE
  (
    (
      (MeetingIscrizioni.IdLocalità) = [forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
    AND (
      (MeetingIscrizioni.Punteggio) > 0
    )
  )
GROUP BY
  MeetingAtleti.CodSocietà;
