SELECT DISTINCT
  GareLocalità.Turno,
  Distanze.Staffetta,
  GareLocalità.GaraNum,
  Distanze.Descrizione AS GaraTxt,
  GareLocalità.Sesso,
  GareLocalità.IdGara,
  Distanze.Descrizione AS DescGara,
  IIf(
    [Distanze]![Staffetta] = -1,
    IIf([Sesso] = "Z", -1, 0),
    0
  ) AS Mistaffetta,
  GareLocalità.IdGaraLocalità,
  GareLocalità.Livello
FROM
  Distanze
  INNER JOIN GareLocalità ON Distanze.IdGara = GareLocalità.IdGara
WHERE
  (
    (
      (GareLocalità.IdLocalità) = [Forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
  )
ORDER BY
  GareLocalità.Turno,
  GareLocalità.GaraNum;
