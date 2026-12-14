INSERT INTO IndiceGare (
  DataTurno, Periodo, Turno, DescTurno,
  GaraNum, Gara, Sesso, IdGaraLocalità
)
SELECT
  LocalitàTurni.DataI,
  LocalitàTurni.Periodo,
  LocalitàTurni.Turno,
  LocalitàTurni.Titolo AS DescTurno,
  GareLocalità.GaraNum,
  GareLocalità.IdGara,
  IIf(
    [GareLocalità]![Sesso] <> "Z",
    [GareLocalità]![Sesso],
    IIf(
      [Distanze]![Staffetta] = -1, "X", [Sesso]![Sesso]
    )
  ) AS Sesso,
  GareLocalità.IdGaraLocalità
FROM
  (
    LocalitàTurni
    INNER JOIN (
      Distanze
      INNER JOIN GareLocalità ON Distanze.IdGara = GareLocalità.IdGara
    ) ON (
      LocalitàTurni.IdLocalità = GareLocalità.IdLocalità
    )
    AND (
      LocalitàTurni.Turno = GareLocalità.Turno
    )
  ),
  Sesso
WHERE
  (
    (
      (GareLocalità.IdLocalità) = [forms]![LocalitàDati]![IdLocalità]
    )
    AND (
      (Sesso.Sesso) = IIf(
        [GareLocalità]![Sesso] <> "Z",
        [GareLocalità]![Sesso],
        IIf(
          [Distanze]![Staffetta] = -1, "Z", "F"
        )
      )
      Or (Sesso.Sesso) = IIf(
        [GareLocalità]![Sesso] <> "Z",
        [GareLocalità]![Sesso],
        IIf(
          [Distanze]![Staffetta] = -1, "Z", "M"
        )
      )
    )
  )
ORDER BY
  LocalitàTurni.Turno,
  GareLocalità.GaraNum,
  IIf(
    [GareLocalità]![Sesso] <> "Z",
    [GareLocalità]![Sesso],
    IIf(
      [Distanze]![Staffetta] = -1, "X", [Sesso]![Sesso]
    )
  );
