UPDATE
  IdGaraLocalità
  INNER JOIN GareLocalità ON (
    IdGaraLocalità.Sesso = GareLocalità.Sesso
  )
  AND (
    IdGaraLocalità.IdGara = GareLocalità.IdGara
  )
  AND (
    IdGaraLocalità.IdLocalità = GareLocalità.IdLocalità
  )
  AND (
    IdGaraLocalità.CategoriaI = GareLocalità.CategoriaI
  )
  AND (
    IdGaraLocalità.CategoriaF = GareLocalità.CategoriaF
  )
SET
  GareLocalità.Id = [IdGaraLocalità]![Id];
