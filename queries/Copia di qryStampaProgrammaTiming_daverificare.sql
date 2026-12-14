SELECT
  QryStampaProgramma.*,
  TempiProgressiviCronologicoBatterie.OraMinutiFineCronologico AS OraMinFineBatteria
FROM
  QryStampaProgramma
  INNER JOIN TempiProgressiviCronologicoBatterie ON (
    QryStampaProgramma.SerieCrono = TempiProgressiviCronologicoBatterie.SerieCrono
  )
  AND (
    QryStampaProgramma.IdLocalità = TempiProgressiviCronologicoBatterie.IdLocalità
  )
  AND (
    QryStampaProgramma.Turno = TempiProgressiviCronologicoBatterie.Turno
  );
