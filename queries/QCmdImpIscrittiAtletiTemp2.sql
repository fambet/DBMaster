INSERT INTO IscrittiAtletiTemp (
  CodiceAtleta, Atleta, Sesso, DataNascita,
  Anno, IdLocalità, CodSocietà, Categoria,
  Cognome, Nome, CodiceRegione
)
SELECT DISTINCT
  ImportaIscrizioni.CodiceAtleta,
  ImportaIscrizioni.Atleta,
  ImportaIscrizioni.Sesso,
  ImportaIscrizioni.DataNascita,
  ImportaIscrizioni.Anno,
  ImportaIscrizioni.IdLocalità,
  ImportaIscrizioni.CodSocietà,
  IIf(
    Int(
      (
        DLookUp("[Stagione]", "Stagione") - [Anno]
      ) / 5
    ) * 5 >= 20,
    Int(
      (
        DLookUp("[Stagione]", "Stagione") - [Anno]
      ) / 5
    ) * 5,
    0
  ) AS Categoria,
  ImportaIscrizioni.Cognome,
  ImportaIscrizioni.Nome,
  ImportaIscrizioni.CodiceRegione
FROM
  (
    Località
    INNER JOIN ImportaIscrizioni ON Località.IdLocalità = ImportaIscrizioni.IdLocalità
  )
  INNER JOIN Società ON ImportaIscrizioni.CodSocietà = Società.CodSocietà
WHERE
  (
    (
      Not (ImportaIscrizioni.CodiceAtleta) Is Null
      And (ImportaIscrizioni.CodiceAtleta) Not Like "X*"
      And (ImportaIscrizioni.CodiceAtleta) <> ""
      And (ImportaIscrizioni.CodiceAtleta) Not Like "?*"
    )
    AND (
      (ImportaIscrizioni.Sesso) <> ""
    )
    AND (
      (ImportaIscrizioni.Anno) > 0
    )
  );
