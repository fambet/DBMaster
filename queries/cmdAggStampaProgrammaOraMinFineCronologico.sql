UPDATE
  StampaProgramma_temp AS B
  INNER JOIN PTSequenza AS O ON (
    B.[IdLocalità] = O.IdManifestazione
  )
  AND (B.Turno = O.Turno)
  AND (B.SerieCrono = O.SerieCrono)
SET
  B.OraMinFineBatteria = O.FinePrevista
WHERE
  O.Tipo = 'Serie';
