SELECT
  GareUomini.CodSocietà,
  Sum([GareUomini]![NumGare]) AS NumGare
FROM
  GareUomini
GROUP BY
  GareUomini.CodSocietà;
