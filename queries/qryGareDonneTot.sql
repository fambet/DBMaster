SELECT
  GareDonne.CodSocietà,
  Sum([GareDonne]![NumGare]) AS NumGare
FROM
  GareDonne
GROUP BY
  GareDonne.CodSocietà;
