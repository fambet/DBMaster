SELECT
  GareLocalità.*,
  Distanze.Descrizione
FROM
  Distanze
  INNER JOIN GareLocalità ON Distanze.IdGara = GareLocalità.IdGara
ORDER BY
  GareLocalità.GaraNum;
