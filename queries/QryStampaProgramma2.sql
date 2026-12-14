SELECT
  B.*,
  O.FinePrevista AS OraMinutiFineCronologico,
  IIf(
    O.InizioPrevisto Is Null,
    '',
    'Inizio previsto ' & Format(O.InizioPrevisto, 'hh:nn')
  ) AS InizioBatteria
FROM
  qryPTDatiStampaSerie AS B
  LEFT JOIN qryPTOrariSerie AS O ON (
    B.IdManifestazione = O.IdManifestazione
  )
  AND (B.Turno = O.Turno)
  AND (B.SerieCrono = O.SerieCrono);
