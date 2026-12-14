SELECT
  ImportaIscrizioni.CodiceAtleta4 AS CodiceAtleta,
  ImportaIscrizioni.Atleta4 AS Atleta,
  ImportaIscrizioni.Sesso4 AS Sesso,
  ImportaIscrizioni.Anno4 AS Anno,
  ImportaIscrizioni.CodSocietà,
  ImportaIscrizioni.Cognome4 AS Cognome,
  ImportaIscrizioni.Nome4 AS Nome,
  Left([codiceatleta4], 3) AS CodiceRegione
FROM
  ImportaIscrizioni
GROUP BY
  ImportaIscrizioni.CodiceAtleta4,
  ImportaIscrizioni.Atleta4,
  ImportaIscrizioni.Sesso4,
  ImportaIscrizioni.Anno4,
  ImportaIscrizioni.CodSocietà,
  ImportaIscrizioni.Cognome4,
  ImportaIscrizioni.Nome4,
  Left([codiceatleta4], 3);
