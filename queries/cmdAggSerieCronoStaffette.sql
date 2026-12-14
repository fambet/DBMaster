UPDATE
  SerieCronoAppoggio
  INNER JOIN Staffette ON (
    SerieCronoAppoggio.IdGaraLocalità = Staffette.IdGaraLocalità
  )
  AND (
    SerieCronoAppoggio.Batteria = Staffette.Batteria
  )
SET
  Staffette.SerieCrono = [SerieCronoAppoggio]![SerieCrono];
