UPDATE
  MeetingIscrizioni
SET
  MeetingIscrizioni.MinG = 0,
  MeetingIscrizioni.SecG = 0,
  MeetingIscrizioni.CentG = 0,
  MeetingIscrizioni.TempoGara = 0
WHERE
  (
    (
      (MeetingIscrizioni.EsitoGara) > 1
    )
  );
