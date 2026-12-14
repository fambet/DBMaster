SELECT
  ImportaIscrizioni.CodiceAtleta3 AS CodiceAtleta,
  ImportaIscrizioni.Atleta3 AS Atleta,
  ImportaIscrizioni.Sesso3 AS Sesso,
  ImportaIscrizioni.Anno3 AS Anno,
  ImportaIscrizioni.CodSocietà,
  ImportaIscrizioni.Cognome3 AS Cognome,
  ImportaIscrizioni.Nome3 AS Nome,
  Left([codiceatleta3], 3) AS CodiceRegione
FROM
  ImportaIscrizioni
GROUP BY
  ImportaIscrizioni.CodiceAtleta3,
  ImportaIscrizioni.Atleta3,
  ImportaIscrizioni.Sesso3,
  ImportaIscrizioni.Anno3,
  ImportaIscrizioni.CodSocietà,
  ImportaIscrizioni.Cognome3,
  ImportaIscrizioni.Nome3,
  Left([codiceatleta3], 3);
