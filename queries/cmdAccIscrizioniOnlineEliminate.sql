INSERT INTO TabCancIscrizioniOnLineEliminate (IdGaraLocalità, CodiceAtleta)
SELECT
  qryIscrizioniOnLineAtleta.IdGaraLocalità,
  qryIscrizioniOnLineAtleta.CodiceAtleta
FROM
  qryIscrizioniOnLineAtleta
  LEFT JOIN ImportaIscrizioni ON (
    qryIscrizioniOnLineAtleta.CodiceAtleta = ImportaIscrizioni.CodiceAtleta
  )
  AND (
    qryIscrizioniOnLineAtleta.IdGara = ImportaIscrizioni.Gara
  )
WHERE
  (
    (
      (ImportaIscrizioni.CodiceAtleta) Is Null
    )
    AND (
      (ImportaIscrizioni.Gara) Is Null
    )
    AND (
      (
        qryIscrizioniOnLineAtleta.CodiceAtleta
      ) Not Like "*X*"
    )
  );
