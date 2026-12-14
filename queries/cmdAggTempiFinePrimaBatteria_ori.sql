UPDATE
  TempiProgressiviCronologicoBatterie
SET
  TempiProgressiviCronologicoBatterie.OraMinutiFineCronologico = CDbl([inizioGare]) + [DurataCronologico]
WHERE
  (
    (
      (
        TempiProgressiviCronologicoBatterie.SerieCrono
      ) = 1
    )
  );
