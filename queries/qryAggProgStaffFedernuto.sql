SELECT
  qryStaffetteLocalità.IdGara,
  qryStaffetteLocalità.CodSocietà,
  qryStaffetteLocalità.CategoriaStaffetta,
  qryStaffetteLocalità.Sesso,
  qryStaffetteLocalità.ProgressivoSocietà
FROM
  qryStaffetteLocalità
WHERE
  (
    (
      (qryStaffetteLocalità.IdGara) In (
        SELECT
          [IdGara]
        FROM
          [qryStaffetteLocalità] As Tmp
        GROUP BY
          [IdGara],
          [CodSocietà],
          [CategoriaStaffetta],
          [Sesso]
        HAVING
          Count(*) > 1
          And [CategoriaStaffetta] = [qryStaffetteLocalità].[CategoriaStaffetta]
          And [Sesso] = [qryStaffetteLocalità].[Sesso]
          And [CodSocietà] = [qryStaffetteLocalità].[CodSocietà]
      )
    )
    AND (
      (
        qryStaffetteLocalità.Esportabile
      ) = True
    )
  )
ORDER BY
  qryStaffetteLocalità.IdGara,
  qryStaffetteLocalità.CodSocietà,
  qryStaffetteLocalità.CategoriaStaffetta,
  qryStaffetteLocalità.Sesso;
