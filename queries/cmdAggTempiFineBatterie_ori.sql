UPDATE
  TempiProgressiviCronologicoBatterie
  INNER JOIN TempiProgressiviCronologicoBatterie AS TempiProgressiviCronologicoBatterie_1 ON (
    TempiProgressiviCronologicoBatterie.Turno = TempiProgressiviCronologicoBatterie_1.Turno
  )
  AND (
    TempiProgressiviCronologicoBatterie.IdLocalità = TempiProgressiviCronologicoBatterie_1.IdLocalità
  )
  AND (
    TempiProgressiviCronologicoBatterie.CronoPre = TempiProgressiviCronologicoBatterie_1.SerieCrono
  )
SET
  TempiProgressiviCronologicoBatterie.OraMinutiFineCronologico = IIf(
    [TempiProgressiviCronologicoBatterie]![flagOrarioFisso] = 0,
    CDbl(
      [TempiProgressiviCronologicoBatterie_1]![OraMinutiFineCronologico]
    ) + [TempiProgressiviCronologicoBatterie]![DurataCronologico]
  )
WHERE
  (
    (
      (
        TempiProgressiviCronologicoBatterie.OraMinutiFineCronologico
      ) Is Null
    )
  );
