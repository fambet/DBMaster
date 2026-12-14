SELECT
  ImportIscrizioniRigaCampi.*
FROM
  ImportIscrizioniRigaCampi
WHERE
  (
    (
      (
        [ImportIscrizioniRigaCampi].[Ordine]
      ) < 99
    )
    And (
      (
        [ImportIscrizioniRigaCampi].[Valido]
      ) = True
    )
  )
ORDER BY
  [ImportIscrizioniRigaCampi].[Ordine];
