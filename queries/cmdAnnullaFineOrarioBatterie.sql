UPDATE
  TempiProgressiviCronologicoBatterie
SET
  TempiProgressiviCronologicoBatterie.OraMinutiFineCronologico = Null
WHERE
  (
    (
      (
        TempiProgressiviCronologicoBatterie.IdLocalità
      ) = [forms]![LocalitàDati]![IdLocalità]
    )
    AND (
      (
        TempiProgressiviCronologicoBatterie.flagOrarioFisso
      ) = False
    )
  );
