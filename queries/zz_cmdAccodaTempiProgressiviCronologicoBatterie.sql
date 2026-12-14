INSERT INTO TempiProgressiviCronologicoBatterie (
  IdLocalità, Turno, GaraNum, IdGaraLocalità,
  SerieCrono, InizioGare, TempoIscrizione,
  DurataCronologico, CronoPre
)
SELECT
  GareLocalità.IdLocalità,
  GareLocalità.Turno,
  GareLocalità.GaraNum,
  MeetingIscrizioni.IdGaraLocalità,
  MeetingIscrizioni.SerieCrono,
  LocalitàTurni.InizioGare,
  Max(
    MeetingIscrizioni.TempoIscrizione
  ) AS MaxDiTempoIscrizione,
  Max(
    (
      [Min] * 60 + [sec] + IIf(
        [SerieCrono] > 1, [Località]![Intervallo],
        0
      )
    ) / 86400
  ) AS DurataCronologico,
  [SerieCrono] - 1 AS CronoPre
FROM
  (
    Località
    INNER JOIN LocalitàTurni ON Località.IdLocalità = LocalitàTurni.IdLocalità
  )
  INNER JOIN (
    GareLocalità
    INNER JOIN MeetingIscrizioni ON GareLocalità.IdgaraLocalità = MeetingIscrizioni.IdGaraLocalità
  ) ON (
    LocalitàTurni.IdLocalità = GareLocalità.IdLocalità
  )
  AND (
    LocalitàTurni.Turno = GareLocalità.Turno
  )
GROUP BY
  GareLocalità.IdLocalità,
  GareLocalità.Turno,
  GareLocalità.GaraNum,
  MeetingIscrizioni.IdGaraLocalità,
  MeetingIscrizioni.SerieCrono,
  LocalitàTurni.InizioGare
HAVING
  (
    (
      (GareLocalità.IdLocalità) = [Forms]![LocalitàDati]![IdLocalità]
    )
  )
ORDER BY
  GareLocalità.Turno,
  GareLocalità.GaraNum;
