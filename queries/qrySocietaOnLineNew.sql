SELECT
  ImportaIscrizioni.CodSocietà,
  ImportaIscrizioni.Società
FROM
  ImportaIscrizioni
GROUP BY
  ImportaIscrizioni.CodSocietà,
  ImportaIscrizioni.Società;
