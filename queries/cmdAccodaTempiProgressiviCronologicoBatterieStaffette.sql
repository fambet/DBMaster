INSERT INTO TempiProgressiviCronologicoBatterieTemp (
  IdLocalità, Turno, SerieCrono, TempoIscrizione,
  DurataCronologico, CronoPre
)
SELECT
  GareLocalità.IdLocalità,
  GareLocalità.Turno,
  Staffette.SerieCrono,
  Max(
    Format([Min], "00")& "." & Format([Sec], "00")& "." & Format([Cent], "00")
  ) AS TempoIscrizione,
  Max(
    (
      [Min] * 60 + [sec] + [GareLocalità]![IntervalloGara]
    ) / 86400
  ) AS DurataCronologico,
  [staffette]![SerieCrono] - 1 AS CronoPre
FROM
  GareLocalità
  INNER JOIN Staffette ON GareLocalità.IdGaraLocalità = Staffette.IdGaraLocalità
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
  Staffette.SerieCrono
HAVING
  (
    (
      (GareLocalità.IdLocalità) = [Forms]![LocalitàDati]![IdLocalità]
    )
    AND (
      (Staffette.SerieCrono) > 0
    )
  )
ORDER BY
  GareLocalità.Turno;
