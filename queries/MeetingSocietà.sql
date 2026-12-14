SELECT DISTINCTROW
  Società.CodSocietà,
  Società.Società
FROM
  (
    Società
    INNER JOIN MeetingAtleti ON Società.CodSocietà = MeetingAtleti.CodSocietà
  )
  INNER JOIN MeetingIscrizioni ON MeetingAtleti.CodiceAtleta = MeetingIscrizioni.CodiceAtleta
WHERE
  (
    (
      (MeetingIscrizioni.IdLocalità) = [Forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
  )
ORDER BY
  Società.Società;
