SELECT
  Staffette.CodSocietà,
  Staffette.IdGaraLocalità,
  Staffette.CategoriaStaffetta,
  Staffette.Sesso,
  Staffette.GaraAssente,
  Staffette.Registrazione INTO Staffette_Duplicate
FROM
  Staffette
WHERE
  (
    (
      (Staffette.CodSocietà) In (
        SELECT
          [CodSocietà]
        FROM
          [Staffette] As Tmp
        GROUP BY
          [CodSocietà],
          [IdGaraLocalità],
          [CategoriaStaffetta],
          [Sesso],
          [GaraAssente]
        HAVING
          Count(*) > 1
          And [IdGaraLocalità] = [Staffette].[IdGaraLocalità]
          And [CategoriaStaffetta] = [Staffette].[CategoriaStaffetta]
          And [Sesso] = [Staffette].[Sesso]
          And [GaraAssente] = [Staffette].[GaraAssente]
      )
    )
  )
ORDER BY
  Staffette.CodSocietà,
  Staffette.IdGaraLocalità,
  Staffette.CategoriaStaffetta,
  Staffette.Sesso,
  Staffette.GaraAssente;
