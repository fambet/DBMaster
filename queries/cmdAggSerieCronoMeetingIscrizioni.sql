UPDATE
  MeetingIscrizioni
  INNER JOIN SerieCronoAppoggio ON (
    MeetingIscrizioni.IdGaraLocalità = SerieCronoAppoggio.IdGaraLocalità
  )
  AND (
    MeetingIscrizioni.Batteria = SerieCronoAppoggio.Batteria
  )
SET
  MeetingIscrizioni.SerieCrono = [SerieCronoAppoggio]![SerieCrono];
