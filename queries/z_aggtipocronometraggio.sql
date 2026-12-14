UPDATE
  GareLocalità
  INNER JOIN MeetingIscrizioni ON GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
SET
  MeetingIscrizioni.TipoCronometraggio = "M"
WHERE
  (
    (
      (GareLocalità.IdLocalità) = 5
    )
    AND (
      (GareLocalità.Turno) = 1
    )
    AND (
      (MeetingIscrizioni.SerieCrono) Between 8
      And 15
    )
  );
