SELECT DISTINCTROW
  Società.*
FROM
  Società
WHERE
  (
    (
      (Società.CodSocietà) <> "000000"
    )
  )
ORDER BY
  Società.Società;
