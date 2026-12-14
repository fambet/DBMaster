INSERT INTO TempiProgressiviCronologicoBatterieTemp (
  IdLocalità, Turno, SerieCrono, TempoIscrizione,
  DurataCronologico, CronoPre
)
SELECT
  GareLocalità.IdLocalità,
  GareLocalità.Turno,
  MeetingIscrizioni.SerieCrono,
  Max(
    MeetingIscrizioni.TempoIscrizione
  ) AS MaxDiTempoIscrizione,
  Max(
    (
      [Min] * 60 + [sec] + [GareLocalità]![IntervalloGara]
    ) / 86400
  ) AS DurataCronologico,
  [MeetingIscrizioni]![SerieCrono] - 1 AS CronoPre
FROM
  GareLocalità
  INNER JOIN MeetingIscrizioni ON GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
WHERE
  (
    (
      (GareLocalità.Livello) = "B"
      Or (GareLocalità.Livello) = "D"
      Or (GareLocalità.Livello) = "S"
      Or (GareLocalità.Livello) = "F"
    )
  )
GROUP BY
  GareLocalità.IdLocalità,
  GareLocalità.Turno,
  MeetingIscrizioni.SerieCrono
HAVING
  (
    (
      (GareLocalità.IdLocalità) = [Forms]![LocalitàDati]![IdLocalità]
    )
    AND (
      (MeetingIscrizioni.SerieCrono) > 0
    )
  )
ORDER BY
  GareLocalità.Turno;
