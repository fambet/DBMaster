SELECT
  IdManifestazione,
  Turno,
  SerieCrono,
  InizioPrevisto,
  FinePrevista,
  DurataSec
FROM
  PTSequenza
WHERE
  Tipo = 'Serie';
