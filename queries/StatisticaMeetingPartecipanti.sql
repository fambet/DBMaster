SELECT DISTINCTROW
  MeetingIscrizioni.IdGaraLocalità,
  Count(MeetingIscrizioni.CodiceAtleta) AS Partecipanti
FROM
  MeetingAtleti
  INNER JOIN MeetingIscrizioni ON MeetingAtleti.CodiceAtleta = MeetingIscrizioni.CodiceAtleta
WHERE
  (
    (
      (MeetingIscrizioni.IdLocalità) = [Forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
  )
GROUP BY
  MeetingIscrizioni.IdGaraLocalità;
