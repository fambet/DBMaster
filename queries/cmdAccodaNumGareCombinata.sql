INSERT INTO CombinataNumGare (IdCombinata, NumGare)
SELECT
  DefCombinata.IdCombinata,
  Count(DefCombinata.IdGara) AS NumGare
FROM
  DefCombinata
WHERE
  (
    (
      (DefCombinata.IdLocalità) = [Forms]![LocalitàDati]![IdLocalità]
    )
  )
GROUP BY
  DefCombinata.IdCombinata;
