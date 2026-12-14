SELECT
  MeetingIscrizioni.IdGaraLocalità,
  MeetingIscrizioni.Batteria,
  MeetingIscrizioni.SerieCrono
FROM
  GareLocalità
  INNER JOIN (
    MeetingAtleti
    INNER JOIN MeetingIscrizioni ON MeetingAtleti.CodiceAtleta = MeetingIscrizioni.CodiceAtleta
  ) ON GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
WHERE
  (
    (
      (GareLocalità.IdLocalità) = [forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
  )
GROUP BY
  MeetingIscrizioni.IdGaraLocalità,
  MeetingIscrizioni.Batteria,
  MeetingIscrizioni.SerieCrono;
UNION
SELECT
  Staffette.IdGaraLocalità,
  Staffette.Batteria,
  Staffette.SerieCrono
FROM
  GareLocalità
  INNER JOIN Staffette ON GareLocalità.IdGaraLocalità = Staffette.IdGaraLocalità
WHERE
  (
    (
      (GareLocalità.IdLocalità) = [forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
  )
GROUP BY
  Staffette.IdGaraLocalità,
  Staffette.Batteria,
  Staffette.SerieCrono;
