INSERT INTO IscrittiAtletiTemp (
  CodiceAtleta, Atleta, Sesso, DataNascita,
  Anno, IdLocalità, CodSocietà, Categoria,
  Cognome, Nome, CodiceRegione, Online
)
SELECT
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
  ImportaIscrizioni.CodiceRegione,
  ImportaIscrizioni.OnLine
FROM
  ImportaIscrizioni
WHERE
  (
    (
      (ImportaIscrizioni.Staffetta) = No
    )
  )
GROUP BY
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
  ),
  ImportaIscrizioni.Cognome,
  ImportaIscrizioni.Nome,
  ImportaIscrizioni.CodiceRegione,
  ImportaIscrizioni.OnLine
HAVING
  (
    (
      (ImportaIscrizioni.Anno) > 0
    )
  );
