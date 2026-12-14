SELECT DISTINCTROW
  Località.Descrizione AS DescLocalità,
  QryRisultatiGen.IdgaraLocalità,
  QryRisultatiGen.Turno,
  QryRisultatiGen.GaraNum,
  Distanze.Descrizione AS DescGara,
  DescSesso.Desc,
  QryRisultatiGen.GaraTxtRisultati,
  Count([QryRisultati]![CodiceAtleta]) AS NumeroAtleti,
  Max(QryRisultatiGen.Staffetta) AS Staff,
  IIf(
    [NumeroAtleti] >= 1,
    IIf([Staff], 4, 1),
    0
  ) AS Oro,
  IIf(
    [NumeroAtleti] > 1,
    IIf([Staff], 4, 1),
    0
  ) AS Argento,
  IIf(
    [NumeroAtleti] > 2,
    IIf([Staff], 4, 1),
    0
  ) AS Bronzo
FROM
  Località
  INNER JOIN (
    GareLocalità
    INNER JOIN (
      (
        QryRisultatiGen
        INNER JOIN Distanze ON QryRisultatiGen.Gara = Distanze.IdGara
      )
      INNER JOIN DescSesso ON QryRisultatiGen.SessoTxt = DescSesso.Sesso
    ) ON GareLocalità.IdGaraLocalità = QryRisultatiGen.IdgaraLocalità
  ) ON Località.IdLocalità = GareLocalità.IdLocalità
GROUP BY
  Località.Descrizione,
  QryRisultatiGen.IdgaraLocalità,
  QryRisultatiGen.Turno,
  QryRisultatiGen.GaraNum,
  Distanze.Descrizione,
  DescSesso.Desc,
  QryRisultatiGen.GaraTxtRisultati;
