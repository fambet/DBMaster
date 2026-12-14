UPDATE
  TempiProgressiviCronologicoBatterie
SET
  TempiProgressiviCronologicoBatterie.OraMinutiFineCronologico = CDbl([inizioGare]) + [DurataCronologico]
WHERE
  (
    (
      (
        TempiProgressiviCronologicoBatterie.InizioGare
      ) Is Not Null
    )
  );
