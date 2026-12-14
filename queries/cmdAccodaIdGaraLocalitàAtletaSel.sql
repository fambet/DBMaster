INSERT INTO Y_TempSelGaraLocalitàAtleta (CodiceAtleta, IdGaraLocalità)
SELECT
  Y_TempGaraLocalitàAtleta.CodiceAtleta,
  Y_TempGaraLocalitàAtleta.IdGaraLocalità
FROM
  Y_TempGaraLocalitàAtleta;
