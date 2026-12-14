SELECT DISTINCT
  LocalitàTurni.Turno,
  LocalitàTurni.DataI,
  LocalitàTurni.Periodo,
  LocalitàTurni.AperturaVasca,
  LocalitàTurni.InizioGare
FROM
  LocalitàTurni
WHERE
  (
    (
      (LocalitàTurni.IdLocalità) = [IdLocalitàImp]
    )
  )
ORDER BY
  LocalitàTurni.Turno;
