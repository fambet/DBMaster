SELECT
  QryRisultati.*,
  qryIscrittiPerSocieta.Tot,
  qryIscrittiPerSocieta.TotPG
FROM
  QryRisultati
  INNER JOIN qryIscrittiPerSocieta ON (
    QryRisultati.CodSocietà = qryIscrittiPerSocieta.CodiceSocietà
  )
  AND (
    QryRisultati.IdLocalità = qryIscrittiPerSocieta.IdLocalità
  );
