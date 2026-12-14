DELETE Staffette.*,
ClSocietaAggiuntivaAgonisti.CodSocietà,
DescCategorie.TipoAtleta
FROM
  (
    DescCategorie
    INNER JOIN (
      Società
      INNER JOIN Staffette ON Società.CodSocietà = Staffette.CodSocietà
    ) ON DescCategorie.Categoria = Staffette.CategoriaStaffetta
  )
  LEFT JOIN ClSocietaAggiuntivaAgonisti ON Società.CodSocietà = ClSocietaAggiuntivaAgonisti.CodSocietà
WHERE
  (
    (
      (
        ClSocietaAggiuntivaAgonisti.CodSocietà
      ) Is Null
    )
    AND (
      (DescCategorie.TipoAtleta) = "A"
    )
  );
