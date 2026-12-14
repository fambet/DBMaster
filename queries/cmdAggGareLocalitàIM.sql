UPDATE
  GareLocalitàImp
  INNER JOIN GareLocalità ON (
    GareLocalitàImp.IdLocalità = GareLocalità.IdLocalità
  )
  AND (
    GareLocalitàImp.IdGara = GareLocalità.IdGara
  )
  AND (
    GareLocalitàImp.Sesso = GareLocalità.Sesso
  )
  AND (
    GareLocalitàImp.Turno = GareLocalità.Turno
  )
  AND (
    GareLocalitàImp.Categoria = GareLocalità.Categoria
  )
SET
  GareLocalità.IdGaraLocalitàOld = [GareLocalitàImp]![IdGaraLocalità];
