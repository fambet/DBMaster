SELECT
  GareLocalità.IdGaraLocalità,
  IIf(
    [DescSesso]![Sesso] = "z",
    Replace(
      [Distanze]![Descrizione], "Staffetta",
      "Mistaffetta"
    ),
    [Distanze]![Descrizione]
  )& IIf(
    [DescSesso]![Sesso] <> "z", [DescSesso]![Desc],
    ""
  ) AS GaraTxt,
  [Distanze]![DescEng] & IIf(
    [DescSesso]![Sesso] <> "z", [DescSesso]![DescSessoEng],
    ""
  ) AS GaraTxtEng
FROM
  Distanze
  INNER JOIN (
    QryUltimaGaraEffettuata
    INNER JOIN (
      GareLocalità
      INNER JOIN DescSesso ON GareLocalità.Sesso = DescSesso.Sesso
    ) ON QryUltimaGaraEffettuata.IdGaraLocalità = GareLocalità.IdGaraLocalità
  ) ON Distanze.IdGara = GareLocalità.IdGara;
