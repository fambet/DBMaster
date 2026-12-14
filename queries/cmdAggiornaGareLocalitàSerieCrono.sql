UPDATE
  GareLocalità
  INNER JOIN IdGaraLocalitaCronologico ON (
    GareLocalità.IdLocalità = IdGaraLocalitaCronologico.IdLocalità
  )
  AND (
    GareLocalità.Turno = IdGaraLocalitaCronologico.Turno
  )
  AND (
    GareLocalità.GaraNum = IdGaraLocalitaCronologico.GaraNum
  )
SET
  GareLocalità.Cronologico = [IdGaraLocalitaCronologico]![SerieCrono];
