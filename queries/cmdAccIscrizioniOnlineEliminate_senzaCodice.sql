INSERT INTO TabCancIscrizioniOnLineEliminate (IdGaraLocalità, CodiceAtleta)
SELECT
  qryIscrizioniOnLineAtleta.IdGaraLocalità,
  qryIscrizioniOnLineAtleta.CodiceAtleta
FROM
  qryIscrizioniOnLineAtleta
  LEFT JOIN ImportaIscrizioni ON (
    qryIscrizioniOnLineAtleta.IdGara = ImportaIscrizioni.Gara
  )
  AND (
    qryIscrizioniOnLineAtleta.Atleta = ImportaIscrizioni.Atleta
  )
  AND (
    qryIscrizioniOnLineAtleta.Sesso = ImportaIscrizioni.Sesso
  )
  AND (
    qryIscrizioniOnLineAtleta.AnnoNascita = ImportaIscrizioni.Anno
  )
  AND (
    qryIscrizioniOnLineAtleta.CodSocietà = ImportaIscrizioni.CodSocietà
  )
WHERE
  (
    (
      (ImportaIscrizioni.Gara) Is Null
    )
    AND (
      (ImportaIscrizioni.Sesso) Is Null
    )
    AND (
      (ImportaIscrizioni.Atleta) Is Null
    )
    AND (
      (ImportaIscrizioni.Anno) Is Null
    )
    AND (
      (ImportaIscrizioni.CodSocietà) Is Null
    )
    AND (
      (
        qryIscrizioniOnLineAtleta.CodiceAtleta
      ) Like "*x*"
    )
  );
