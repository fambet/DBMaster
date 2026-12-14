SELECT
  Distanze.Gara,
  GareLocalità.IdLocalità,
  GareLocalità.GaraNum
FROM
  Distanze
  INNER JOIN GareLocalità ON Distanze.IdGara = GareLocalità.IdGara
WHERE
  (
    (
      (Distanze.Staffetta) = No
    )
  );
