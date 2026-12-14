SELECT DISTINCTROW
  Società.*,
  Società.Società AS Denominazione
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
