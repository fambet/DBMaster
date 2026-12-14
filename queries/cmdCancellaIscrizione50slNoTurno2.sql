DELETE MeetingIscrizioni.*,
GareLocalità.IdLocalità,
GareLocalità.IdGara,
GareLocalità.Turno
FROM
  GareLocalità
  INNER JOIN MeetingIscrizioni ON GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
WHERE
  (
    (
      (GareLocalità.IdLocalità) = 4
    )
    AND (
      (GareLocalità.IdGara) = "50sl"
    )
    AND (
      (GareLocalità.Turno) <> 2
    )
  );
