SELECT
  ImportaIscrizioni.CodiceAtleta2 AS CodiceAtleta,
  ImportaIscrizioni.Atleta2 AS Atleta,
  ImportaIscrizioni.Sesso2 AS Sesso,
  ImportaIscrizioni.Anno2 AS Anno,
  ImportaIscrizioni.CodSocietà,
  ImportaIscrizioni.Cognome2 AS Cognome,
  ImportaIscrizioni.Nome2 AS Nome,
  Left([codiceatleta2], 3) AS CodiceRegione
FROM
  ImportaIscrizioni
GROUP BY
  ImportaIscrizioni.CodiceAtleta2,
  ImportaIscrizioni.Atleta2,
  ImportaIscrizioni.Sesso2,
  ImportaIscrizioni.Anno2,
  ImportaIscrizioni.CodSocietà,
  ImportaIscrizioni.Cognome2,
  ImportaIscrizioni.Nome2,
  Left([codiceatleta2], 3);
