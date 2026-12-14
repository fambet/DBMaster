SELECT
  GareLocalità.IdGaraLocalità,
  - Int(
    - Avg([Min] * 60 + [Sec] + [Cent] / 100)
  ) AS TMedio
FROM
  GareLocalità
  INNER JOIN qryGareStaffette ON GareLocalità.IdGaraLocalità = qryGareStaffette.IdGaraLocalità
WHERE
  (
    (
      (GareLocalità.IdLocalità) = [forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
    AND (
      ([Min] + [sec] + [cent]) > 0
    )
  )
GROUP BY
  GareLocalità.IdGaraLocalità;
