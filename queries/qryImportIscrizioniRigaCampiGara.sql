SELECT
  ImportIscrizioniRigaCampi.*
FROM
  ImportIscrizioniRigaCampi
WHERE
  (
    (
      (
        ImportIscrizioniRigaCampi.Ordine
      ) = 99
    )
    AND (
      (
        ImportIscrizioniRigaCampi.Valido
      ) = True
    )
  )
ORDER BY
  ImportIscrizioniRigaCampi.Ordine;
