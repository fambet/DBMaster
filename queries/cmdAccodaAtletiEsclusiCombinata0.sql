INSERT INTO CodiciAtletaDaCancTemp (CodiceAtleta)
SELECT
  qryConteggioGareCombinataMeetingIscrizioni.CodiceAtleta
FROM
  qryConteggioGareCombinataMeetingIscrizioni
  LEFT JOIN qryConteggioGareCombinata ON (
    qryConteggioGareCombinataMeetingIscrizioni.IdCombinata = qryConteggioGareCombinata.IdCombinata
  )
  AND (
    qryConteggioGareCombinataMeetingIscrizioni.NumGare = qryConteggioGareCombinata.NumGare
  )
WHERE
  (
    (
      (
        qryConteggioGareCombinata.IdCombinata
      ) Is Null
    )
    AND (
      (
        qryConteggioGareCombinata.NumGare
      ) Is Null
    )
  );
