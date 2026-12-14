INSERT INTO StatisticaTxt (Descrizione, Valore)
SELECT
  "Percentuale Assenti" AS Descrizione,
  Format(
    (
      1 -(
        Sum([PresentiUTxt]) + Sum([PresentiDTxt])
      ) /(
        Sum([IscrittiUTxt]) + Sum([IscrittidTxt])
      )
    ) * 100,
    "#.00"
  ) AS Valore
FROM
  Statistica
GROUP BY
  "Percentuale Assenti";
