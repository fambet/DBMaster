INSERT INTO IdGaraLocalitaCronologicoTemp (
  IdLocalità, Turno, SerieCrono, GaraNum
)
SELECT
  GareLocalità.IdLocalità,
  GareLocalità.Turno,
  Staffette.SerieCrono,
  GareLocalità.GaraNum
FROM
  GareLocalità
  INNER JOIN Staffette ON GareLocalità.IdgaraLocalità = Staffette.IdGaraLocalità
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
  Staffette.SerieCrono,
  GareLocalità.GaraNum
HAVING
  (
    (
      (GareLocalità.IdLocalità) = [Forms]![LocalitàDati]![IdLocalità]
    )
    AND (
      (Staffette.SerieCrono) > 0
    )
  )
ORDER BY
  GareLocalità.Turno,
  Staffette.SerieCrono,
  GareLocalità.GaraNum;
