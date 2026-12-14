UPDATE
  TempiProgressiviCronologicoBatterie
  INNER JOIN TempiProgressiviCronologicoBatterie AS TempiProgressiviCronologicoBatterie_1 ON (
    TempiProgressiviCronologicoBatterie.CronoPre = TempiProgressiviCronologicoBatterie_1.SerieCrono
  )
  AND (
    TempiProgressiviCronologicoBatterie.IdLocalità = TempiProgressiviCronologicoBatterie_1.IdLocalità
  )
  AND (
    TempiProgressiviCronologicoBatterie.Turno = TempiProgressiviCronologicoBatterie_1.Turno
  )
SET
  TempiProgressiviCronologicoBatterie.OraMinutiFineCronologico = CDbl(
    [TempiProgressiviCronologicoBatterie_1]![OraMinutiFineCronologico]
  ) + [TempiProgressiviCronologicoBatterie]![DurataCronologico]
WHERE
  (
    (
      (
        TempiProgressiviCronologicoBatterie.OraMinutiFineCronologico
      ) Is Null
    )
  );
