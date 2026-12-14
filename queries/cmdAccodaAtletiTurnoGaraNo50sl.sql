INSERT INTO AtletiTurnoGaraNo50sl (IdLocalità, Turno, CodiceAtleta)
SELECT
  GareLocalità.IdLocalità,
  GareLocalità.Turno,
  MeetingIscrizioni.CodiceAtleta
FROM
  GareLocalità
  INNER JOIN MeetingIscrizioni ON GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
WHERE
  (
    (
      (GareLocalità.IdLocalità) = 4
    )
    AND (
      (GareLocalità.IdGara) <> "50sl"
    )
  );
