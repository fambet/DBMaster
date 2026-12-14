UPDATE
  TempiProgressiviCronologicoBatterie
  INNER JOIN GareLocalità ON (
    TempiProgressiviCronologicoBatterie.SerieCrono = GareLocalità.Cronologico
  )
  AND (
    TempiProgressiviCronologicoBatterie.IdLocalità = GareLocalità.IdLocalità
  )
  AND (
    TempiProgressiviCronologicoBatterie.Turno = GareLocalità.Turno
  )
SET
  TempiProgressiviCronologicoBatterie.InizioGare = [GareLocalità]![inizioGara]
WHERE
  (
    (
      Not (GareLocalità.inizioGara) Is Null
    )
  );
