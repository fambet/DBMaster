INSERT INTO CodiciAtletaDaCancTemp (CodiceAtleta)
SELECT
  CombinataDettaglio.CodiceAtleta
FROM
  CombinataDettaglio
WHERE
  (
    (
      (CombinataDettaglio.TempoGara) > 900
    )
  );
