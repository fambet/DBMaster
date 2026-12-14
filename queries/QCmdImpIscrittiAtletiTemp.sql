INSERT INTO IscrittiAtletiTemp (
  Cognome, Nome, CodiceRegione, CodFiscale,
  CodiceAtleta, Atleta, Sesso, DataNascita,
  Anno, IdLocalità, CodSocietà, Categoria
)
SELECT
  ImportaIscrizioni.Cognome,
  ImportaIscrizioni.Nome,
  ImportaIscrizioni.CodiceRegione,
  ImportaIscrizioni.CodFiscale,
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
  ) AS Categoria
FROM
  ImportaIscrizioni
  LEFT JOIN QryAtletiDoppi ON (
    ImportaIscrizioni.CodSocietà = QryAtletiDoppi.CodSocietàCampo
  )
  AND (
    ImportaIscrizioni.Anno = QryAtletiDoppi.AnnoNascitaCampo
  )
  AND (
    ImportaIscrizioni.Sesso = QryAtletiDoppi.SessoCampo
  )
  AND (
    ImportaIscrizioni.Atleta = QryAtletiDoppi.AtletaCampo
  )
WHERE
  (
    (
      (ImportaIscrizioni.Staffetta) = No
    )
    AND (
      (QryAtletiDoppi.AtletaCampo) Is Null
    )
    AND (
      (QryAtletiDoppi.SessoCampo) Is Null
    )
    AND (
      (
        QryAtletiDoppi.AnnoNascitaCampo
      ) Is Null
    )
    AND (
      (QryAtletiDoppi.CodSocietàCampo) Is Null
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
  ImportaIscrizioni.CodFiscale
HAVING
  (
    (
      (ImportaIscrizioni.Sesso) <> ""
    )
    AND (
      (ImportaIscrizioni.Anno) > 0
    )
  );
