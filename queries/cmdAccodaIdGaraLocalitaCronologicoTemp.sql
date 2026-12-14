INSERT INTO IdGaraLocalitaCronologicoTemp (
  IdLocalità, Turno, SerieCrono, GaraNum
)
SELECT
  GareLocalità.IdLocalità,
  GareLocalità.Turno,
  MeetingIscrizioni.SerieCrono,
  GareLocalità.GaraNum
FROM
  GareLocalità
  INNER JOIN MeetingIscrizioni ON GareLocalità.IdgaraLocalità = MeetingIscrizioni.IdGaraLocalità
WHERE
  (
    (
      (GareLocalità.Livello) = "B"
      Or (GareLocalità.Livello) = "D"
      Or (GareLocalità.Livello) = "S"
      Or (GareLocalità.Livello) = "F"
    )
  )
GROUP BY
  GareLocalità.IdLocalità,
  GareLocalità.Turno,
  MeetingIscrizioni.SerieCrono,
  GareLocalità.GaraNum
HAVING
  (
    (
      (GareLocalità.IdLocalità) = [Forms]![LocalitàDati]![IdLocalità]
    )
    AND (
      (MeetingIscrizioni.SerieCrono) > 0
    )
  )
ORDER BY
  GareLocalità.Turno,
  MeetingIscrizioni.SerieCrono,
  GareLocalità.GaraNum;
