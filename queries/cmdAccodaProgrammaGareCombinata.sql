INSERT INTO NumGaraCombinata (
  IdLocalità, IdCombinata, Sesso, Turno,
  GaraNum, IdGaraLocalità, IdGara,
  NumGaraCombinata
)
SELECT
  CombinataDettaglio.IdLocalità,
  CombinataDettaglio.IdCombinata,
  GareLocalità.Sesso,
  GareLocalità.Turno,
  GareLocalità.GaraNum,
  CombinataDettaglio.IdGaraLocalità,
  CombinataDettaglio.IdGara,
  0 AS NumGaraCombinata
FROM
  CombinataDettaglio
  INNER JOIN GareLocalità ON CombinataDettaglio.IdGaraLocalità = GareLocalità.IdGaraLocalità
GROUP BY
  CombinataDettaglio.IdLocalità,
  CombinataDettaglio.IdCombinata,
  GareLocalità.Sesso,
  GareLocalità.Turno,
  GareLocalità.GaraNum,
  CombinataDettaglio.IdGaraLocalità,
  CombinataDettaglio.IdGara,
  0
HAVING
  (
    (
      (CombinataDettaglio.IdCombinata) > 0
    )
  )
ORDER BY
  GareLocalità.Sesso,
  GareLocalità.Turno,
  GareLocalità.GaraNum;
