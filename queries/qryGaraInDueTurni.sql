SELECT
  qryAtletiGaraTurni.Società,
  qryAtletiGaraTurni.Atleta,
  qryAtletiGaraTurni.[T 1],
  qryAtletiGaraTurni.[T 2]
FROM
  qryAtletiGaraTurni
WHERE
  (
    (
      (qryAtletiGaraTurni.[T 1]) <> ""
    )
    AND (
      (qryAtletiGaraTurni.[T 2]) <> ""
    )
  )
ORDER BY
  qryAtletiGaraTurni.Società,
  qryAtletiGaraTurni.Atleta;
