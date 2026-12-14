SELECT
  GareLocalità.Turno,
  MeetingIscrizioni.SerieCrono,
  MeetingIscrizioni.IdGaraLocalità INTO TurnoSeriCronoIdGaralocalita
FROM
  GareLocalità
  INNER JOIN MeetingIscrizioni ON GareLocalità.IdgaraLocalità = MeetingIscrizioni.IdGaraLocalità
WHERE
  (
    (
      (GareLocalità.IdLocalità) = [forms]![LocalitàDati]![IdLocalità]
    )
  )
GROUP BY
  GareLocalità.Turno,
  MeetingIscrizioni.SerieCrono,
  MeetingIscrizioni.IdGaraLocalità;
