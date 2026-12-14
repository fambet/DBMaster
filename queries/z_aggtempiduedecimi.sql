UPDATE
  GareLocalità
  INNER JOIN MeetingIscrizioni ON GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
SET
  MeetingIscrizioni.TempoGara = Format([TempoGara], "Fixed") + 0.2
WHERE
  (
    (
      (GareLocalità.TipoCrono) = "m"
    )
  );
