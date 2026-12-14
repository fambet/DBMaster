SELECT
  GareLocalità.IdLocalità,
  GareLocalità.IdGara
FROM
  Distanze
  INNER JOIN GareLocalità ON Distanze.IdGara = GareLocalità.IdGara
WHERE
  (
    (
      (GareLocalità.IdLocalità) = [LocalitàImp]
    )
    AND (
      (GareLocalità.IdGara) Like [GaraImp]
    )
    AND (
      (Distanze.Staffetta) = No
    )
    AND (
      (GareLocalità.TipoCrono) = "a"
    )
    AND (
      (GareLocalità.IdVasca) = 50
    )
  );
