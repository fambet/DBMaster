SELECT
  Max(
    [MeetingIscrizioni]![SerieCrono]
  ) AS Batteria
FROM
  GareLocalità
  INNER JOIN MeetingIscrizioni ON GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
WHERE
  (
    (
      (GareLocalità.IdLocalità) = [forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
    AND (
      (GareLocalità.Turno) = [forms]![ImpostaLocalitàMeeting]![Turno]
    )
  );
