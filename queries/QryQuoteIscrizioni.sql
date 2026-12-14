SELECT
  [QuotaPerGara].[IdLocalità],
  [QuotaPerGara].[Staffetta],
  Min([QuotaPerGara]![Importo]) AS QuotaPerGara
FROM
  QuotaPerGara
GROUP BY
  [QuotaPerGara].[IdLocalità],
  [QuotaPerGara].[Staffetta];
