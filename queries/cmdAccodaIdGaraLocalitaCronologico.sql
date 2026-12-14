INSERT INTO IdGaraLocalitaCronologico (
  IdLocalità, Turno, GaraNum, SerieCrono
)
SELECT
  IdGaraLocalitaCronologicoTemp.IdLocalità,
  IdGaraLocalitaCronologicoTemp.Turno,
  IdGaraLocalitaCronologicoTemp.GaraNum,
  IdGaraLocalitaCronologicoTemp.SerieCrono
FROM
  IdGaraLocalitaCronologicoTemp
ORDER BY
  IdGaraLocalitaCronologicoTemp.Turno,
  IdGaraLocalitaCronologicoTemp.GaraNum,
  IdGaraLocalitaCronologicoTemp.SerieCrono;
