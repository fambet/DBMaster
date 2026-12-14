DELETE Staffette.*,
ClSocietaAggiuntivaMaster.CodSocietà,
DescCategorie.TipoAtleta
FROM
  DescCategorie
  INNER JOIN (
    (
      Società
      LEFT JOIN ClSocietaAggiuntivaMaster ON Società.CodSocietà = ClSocietaAggiuntivaMaster.CodSocietà
    )
    INNER JOIN Staffette ON Società.CodSocietà = Staffette.CodSocietà
  ) ON DescCategorie.Categoria = Staffette.CategoriaStaffetta
WHERE
  (
    (
      (
        ClSocietaAggiuntivaMaster.CodSocietà
      ) Is Null
    )
    AND (
      (DescCategorie.TipoAtleta) = "m"
    )
  );
