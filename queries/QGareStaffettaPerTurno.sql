SELECT
  GareLocalità.IdGaraLocalità,
  [Distanze]![Descrizione] & " " & [DescSesso]![Desc] AS GaraTxt
FROM
  Distanze
  INNER JOIN (
    GareLocalità
    INNER JOIN DescSesso ON GareLocalità.Sesso = DescSesso.Sesso
  ) ON Distanze.IdGara = GareLocalità.IdGara
WHERE
  (
    (
      (Distanze.Staffetta) = Yes
    )
    AND (
      (GareLocalità.IdLocalità) = [Forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
    AND (
      (GareLocalità.Turno) = [Forms]![ImpostaLocalitàMeeting]![Turno]
    )
  )
ORDER BY
  GareLocalità.IdGaraLocalità;
