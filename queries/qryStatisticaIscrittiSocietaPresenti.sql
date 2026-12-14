PARAMETERS [forms]![ImpostaLocalitàMeeting]![CercaLocalità] Long;
TRANSFORM
  Count(MeetingIscritti.CodiceAtleta) AS Num
SELECT
  Società.Società,
  Count(MeetingIscritti.CodiceAtleta) AS Presenti
FROM
  (
    Società
    INNER JOIN MeetingAtleti ON Società.CodSocietà = MeetingAtleti.CodSocietà
  )
  INNER JOIN MeetingIscritti ON MeetingAtleti.CodiceAtleta = MeetingIscritti.CodiceAtleta
WHERE
  (
    (
      (MeetingIscritti.IdLocalità) = [forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
  )
GROUP BY
  Società.Società
PIVOT
  MeetingAtleti.Sesso;
