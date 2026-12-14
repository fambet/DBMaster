UPDATE
  TurnoSeriCronoIdGaralocalita
  INNER JOIN TempiProgressiviCronologicoBatterie ON (
    TurnoSeriCronoIdGaralocalita.Turno = TempiProgressiviCronologicoBatterie.Turno
  )
  AND (
    TurnoSeriCronoIdGaralocalita.SerieCrono = TempiProgressiviCronologicoBatterie.SerieCrono
  )
SET
  TempiProgressiviCronologicoBatterie.IdGaraLocalità = [TurnoSeriCronoIdGaralocalita]![IdGaraLocalità];
