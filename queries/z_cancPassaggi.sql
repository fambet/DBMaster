DELETE MeetingIscrizioni.SerieCrono,
GareLocalità.Turno,
GareLocalità.IdLocalità,
Passaggi.*
FROM
  (
    GareLocalità
    INNER JOIN (
      MeetingAtleti
      INNER JOIN MeetingIscrizioni ON MeetingAtleti.CodiceAtleta = MeetingIscrizioni.CodiceAtleta
    ) ON GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
  )
  INNER JOIN Passaggi ON (
    MeetingIscrizioni.IdGaraLocalità = Passaggi.IdGaraLocalità
  )
  AND (
    MeetingIscrizioni.CodiceAtleta = Passaggi.CodiceAtleta
  )
WHERE
  (
    (
      (MeetingIscrizioni.SerieCrono) Between 8
      And 15
    )
    AND (
      (GareLocalità.Turno) = 1
    )
    AND (
      (GareLocalità.IdLocalità) = 5
    )
  );
