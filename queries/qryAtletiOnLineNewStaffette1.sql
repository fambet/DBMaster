SELECT
  ImportaIscrizioni.CodiceAtleta1 AS CodiceAtleta,
  ImportaIscrizioni.Atleta1 AS Atleta,
  ImportaIscrizioni.Sesso1 AS Sesso,
  ImportaIscrizioni.Anno1 AS Anno,
  ImportaIscrizioni.CodSocietà,
  ImportaIscrizioni.Cognome1 AS Cognome,
  ImportaIscrizioni.Nome1 AS Nome,
  Left([codiceatleta1], 3) AS CodiceRegione
FROM
  ImportaIscrizioni
GROUP BY
  ImportaIscrizioni.CodiceAtleta1,
  ImportaIscrizioni.Atleta1,
  ImportaIscrizioni.Sesso1,
  ImportaIscrizioni.Anno1,
  ImportaIscrizioni.CodSocietà,
  ImportaIscrizioni.Cognome1,
  ImportaIscrizioni.Nome1,
  Left([codiceatleta1], 3);
