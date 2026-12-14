INSERT INTO CodiciAtletaDaCancTemp (CodiceAtleta)
SELECT
  CombinataDettaglio.CodiceAtleta
FROM
  CombinataDettaglio
WHERE
  (
    (
      (CombinataDettaglio.IdLocalità) = [forms]![LocalitàDati]![IdLocalità]
    )
  )
GROUP BY
  CombinataDettaglio.CodiceAtleta
HAVING
  (
    (
      (
        Count(CombinataDettaglio.IdGara)
      ) < DLookUp("NumGare", "CombinataNumgare")
    )
  );
