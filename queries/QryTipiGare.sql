SELECT
  GareLocalità.IdLocalità,
  GareLocalità.IdGara,
  GareLocalità.TipoCrono,
  GareLocalità.IdVasca,
  GareLocalità.Corsie
FROM
  Distanze
  INNER JOIN GareLocalità ON Distanze.IdGara = GareLocalità.IdGara
GROUP BY
  GareLocalità.IdLocalità,
  GareLocalità.IdGara,
  GareLocalità.TipoCrono,
  GareLocalità.IdVasca,
  GareLocalità.Corsie,
  Distanze.Staffetta
HAVING
  (
    (
      (GareLocalità.IdLocalità) = [LocalitàImp]
    )
    AND (
      (GareLocalità.IdGara) Like [GaraImp]
    )
    AND (
      (GareLocalità.TipoCrono) = [CronoImp]
    )
    AND (
      (GareLocalità.IdVasca) = [VascaImp]
    )
    AND (
      (Distanze.Staffetta) = No
    )
  );
