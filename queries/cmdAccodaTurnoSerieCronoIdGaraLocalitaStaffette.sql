INSERT INTO TurnoSeriCronoIdGaralocalita (
  Turno, SerieCrono, IdGaraLocalità
)
SELECT
  GareLocalità.Turno,
  Staffette.SerieCrono,
  Staffette.IdGaraLocalità
FROM
  GareLocalità
  INNER JOIN Staffette ON GareLocalità.IdgaraLocalità = Staffette.IdGaraLocalità
WHERE
  (
    (
      (GareLocalità.IdLocalità) = [forms]![LocalitàDati]![IdLocalità]
    )
  )
GROUP BY
  GareLocalità.Turno,
  Staffette.SerieCrono,
  Staffette.IdGaraLocalità;
