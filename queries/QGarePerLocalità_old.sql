SELECT
  GareLocalità.*,
  Distanze.Descrizione AS Descgara,
  Distanze.Staffetta,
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
      (GareLocalità.IdLocalità) = [Forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
    AND (
      (GareLocalità.Turno) = [Forms]![ImpostaLocalitàMeeting]![Turno]
    )
  )
ORDER BY
  GareLocalità.IdGaraLocalità;
