SELECT
  QryRisultatiGenRicevute.Idlocalità,
  QryRisultatiGenRicevute.DescLocalità,
  QryRisultatiGenRicevute.CodSocietà,
  QryRisultatiGenRicevute.Società,
  QryRisultatiGenRicevute.Staffetta,
  IIf(
    [QryRisultatiGenRicevute]![Staffetta],
    "Staffette", "Iscrizioni"
  ) AS DescIscrizione,
  Società.DescRicevuta,
  QryQuoteIscrizioni.QuotaPerGara,
  Count(
    QryRisultatiGenRicevute.CodiceAtleta
  ) AS Numero,
  Sum(
    QryQuoteIscrizioni.QuotaPerGara
  ) AS ImportoTot,
  0 AS Progressivo INTO RicevuteT1
FROM
  (
    QryQuoteIscrizioni
    INNER JOIN QryRisultatiGenRicevute ON (
      QryQuoteIscrizioni.Staffetta = QryRisultatiGenRicevute.Staffetta
    )
    AND (
      QryQuoteIscrizioni.IdLocalità = QryRisultatiGenRicevute.Idlocalità
    )
  )
  INNER JOIN Società ON QryRisultatiGenRicevute.CodSocietà = Società.CodSocietà
GROUP BY
  QryRisultatiGenRicevute.Idlocalità,
  QryRisultatiGenRicevute.DescLocalità,
  QryRisultatiGenRicevute.CodSocietà,
  QryRisultatiGenRicevute.Società,
  QryRisultatiGenRicevute.Staffetta,
  IIf(
    [QryRisultatiGenRicevute]![Staffetta],
    "Staffette", "Iscrizioni"
  ),
  Società.DescRicevuta,
  QryQuoteIscrizioni.QuotaPerGara,
  0;
