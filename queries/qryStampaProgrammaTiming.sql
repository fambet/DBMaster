SELECT
  B.*,
  O.InizioPrevisto AS OraInizioSeriePT,
  O.FinePrevista AS OraMinFineBatteria,
  G.InizioPrevisto AS OraInizioGaraPT,
  G.FinePrevista AS OraFineGaraPT
FROM
  (
    QryStampaProgramma AS B
    LEFT JOIN qryPTOrariSerie AS O ON (
      B.[IdLocalità] = O.IdManifestazione
    )
    AND (B.Turno = O.Turno)
    AND (B.SerieCrono = O.SerieCrono)
  )
  LEFT JOIN qryPTStampaOrariGara AS G ON (
    B.[IdLocalità] = G.IdManifestazione
  )
  AND (B.Turno = G.Turno)
  AND (B.[IdGaraLocalità] = G.IdGara);
