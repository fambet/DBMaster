INSERT INTO TempiProgressiviCronologicoBatterie (
  IdLocalità, Turno, GaraNum, IdGaraLocalità,
  SerieCrono, InizioGare, TempoIscrizione,
  DurataCronologico, CronoPre
)
SELECT
  GareLocalità.IdLocalità,
  GareLocalità.Turno,
  GareLocalità.GaraNum,
  QryRisultatiGenPerOrari.IdGaraLocalità,
  QryRisultatiGenPerOrari.SerieCrono,
  LocalitàTurni.InizioGare,
  Max(
    QryRisultatiGenPerOrari.TempoIscrizioneTxt
  ) AS TempoIscrizione,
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
    (
      Località
      INNER JOIN LocalitàTurni ON Località.IdLocalità = LocalitàTurni.IdLocalità
    )
    INNER JOIN GareLocalità ON (
      LocalitàTurni.IdLocalità = GareLocalità.IdLocalità
    )
    AND (
      LocalitàTurni.Turno = GareLocalità.Turno
    )
  )
  INNER JOIN QryRisultatiGenPerOrari ON GareLocalità.IdGaraLocalità = QryRisultatiGenPerOrari.IdgaraLocalità
GROUP BY
  GareLocalità.IdLocalità,
  GareLocalità.Turno,
  GareLocalità.GaraNum,
  QryRisultatiGenPerOrari.IdGaraLocalità,
  QryRisultatiGenPerOrari.SerieCrono,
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
