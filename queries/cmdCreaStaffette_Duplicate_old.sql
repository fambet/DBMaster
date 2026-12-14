SELECT
  Staffette.IdGaraLocalità,
  Staffette.CodSocietà,
  Staffette.CategoriaStaffetta,
  Staffette.Sesso,
  Staffette.Registrazione INTO Staffette_Duplicate
FROM
  Staffette
WHERE
  (
    (
      (Staffette.IdGaraLocalità) In (
        SELECT
          [IdGaraLocalità]
        FROM
          [Staffette] As Tmp
        GROUP BY
          [IdGaraLocalità],
          [CodSocietà],
          [CategoriaStaffetta],
          [Sesso]
        HAVING
          Count(*) > 1
          And [CodSocietà] = [Staffette].[CodSocietà]
          And [CategoriaStaffetta] = [Staffette].[CategoriaStaffetta]
          And [Sesso] = [Staffette].[Sesso]
      )
    )
    AND (
      (Staffette.GaraAssente) = False
    )
  )
ORDER BY
  Staffette.IdGaraLocalità,
  Staffette.CodSocietà,
  Staffette.CategoriaStaffetta,
  Staffette.Sesso;
