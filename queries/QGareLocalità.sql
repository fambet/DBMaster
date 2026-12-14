SELECT
  GareLocalità.*,
  Località.UnioneTurni,
  Località.Descrizione AS Descgara,
  Distanze.Staffetta,
  LocalitàTurni.Titolo,
  LocalitàTurni.DataI,
  LocalitàTurni.Periodo,
  LocalitàTurni.AperturaVasca,
  LocalitàTurni.InizioGare,
  Località.Descrizione AS DescLocalità,
  GareLocalità.IdVasca AS Vasca
FROM
  LocalitàTurni
  INNER JOIN (
    Distanze
    INNER JOIN (
      Località
      INNER JOIN (
        GareLocalità
        INNER JOIN DescSesso ON GareLocalità.[Sesso] = DescSesso.[Sesso]
      ) ON Località.[IdLocalità] = GareLocalità.[IdLocalità]
    ) ON Distanze.[IdGara] = GareLocalità.[IdGara]
  ) ON (
    LocalitàTurni.[Turno] = GareLocalità.[Turno]
  )
  AND (
    LocalitàTurni.[IdLocalità] = GareLocalità.[IdLocalità]
  )
ORDER BY
  GareLocalità.IdLocalità,
  GareLocalità.Turno,
  GareLocalità.GaraNum,
  GareLocalità.IdGaraLocalità;
