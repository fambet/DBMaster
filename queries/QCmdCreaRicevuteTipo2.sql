INSERT INTO RicevuteT2 (
  Idlocalità, DescLocalità, CodSocietà,
  Società, DescRicevuta, Staffetta,
  TipoGara, GruppoGare, QuotaPerGara,
  Numero, ImportoTot, DescIscrizione,
  Progressivo
)
SELECT
  QryGarePerSocietà.Idlocalità,
  QryGarePerSocietà.DescLocalità,
  QryGarePerSocietà.CodSocietà,
  QryGarePerSocietà.Società,
  Società.DescRicevuta,
  QryGarePerSocietà.Staffetta,
  IIf(
    [QryGarePerSocietà]![Staffetta],
    "Staffette", "Gare"
  ) AS TipoGara,
  QuotaPerGara.NumGare AS GruppoGare,
  QuotaPerGara.Importo AS QuotaPerGara,
  Count(QryGarePerSocietà.CodiceAtleta) AS Numero,
  Sum([QuotaPerGara]![Importo]) AS ImportoTot,
  Max(
    IIf(
      [QryGarePerSocietà]![Staffetta],
      "Staffette Iscritte", "Atleti Iscritti a n° " & [GruppoGare] & " Gare "
    )
  ) AS DescIscrizione,
  0 AS Progressivo
FROM
  (
    QryGarePerSocietà
    INNER JOIN QuotaPerGara ON (
      QryGarePerSocietà.Staffetta = QuotaPerGara.Staffetta
    )
    AND (
      QryGarePerSocietà.Idlocalità = QuotaPerGara.IdLocalità
    )
    AND (
      QryGarePerSocietà.NumGare = QuotaPerGara.NumGare
    )
  )
  INNER JOIN Società ON QryGarePerSocietà.CodSocietà = Società.CodSocietà
GROUP BY
  QryGarePerSocietà.Idlocalità,
  QryGarePerSocietà.DescLocalità,
  QryGarePerSocietà.CodSocietà,
  QryGarePerSocietà.Società,
  Società.DescRicevuta,
  QryGarePerSocietà.Staffetta,
  IIf(
    [QryGarePerSocietà]![Staffetta],
    "Staffette", "Gare"
  ),
  QuotaPerGara.NumGare,
  QuotaPerGara.Importo,
  0;
