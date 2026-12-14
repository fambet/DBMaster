UPDATE
  GareLocalità AS GareLocalità_1
  INNER JOIN (
    (
      AtletiTurnoGaraNo50sl
      INNER JOIN GareLocalità ON (
        AtletiTurnoGaraNo50sl.IdLocalità = GareLocalità.IdLocalità
      )
      AND (
        AtletiTurnoGaraNo50sl.Turno = GareLocalità.Turno
      )
    )
    INNER JOIN MeetingIscrizioni ON AtletiTurnoGaraNo50sl.CodiceAtleta = MeetingIscrizioni.CodiceAtleta
  ) ON (
    GareLocalità_1.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
  )
  AND (
    GareLocalità_1.IdLocalità = AtletiTurnoGaraNo50sl.IdLocalità
  )
SET
  MeetingIscrizioni.IdGaraLocalità = [GareLocalità]![IdGaraLocalità]
WHERE
  (
    (
      (GareLocalità.IdGara) = "50sl"
    )
    AND (
      (GareLocalità_1.IdGara) = "50sl"
    )
  );
