SELECT
  Società.Società,
  GareLocalità.IdGara AS Gara,
  IIf([GareLocalità]![Sesso] = "Z", "X") AS Sesso,
  Staffette.CategoriaStaffetta AS Categoria,
  Staffette.DescStaffettone AS Atleti,
  Società.CodSocietà
FROM
  Società
  INNER JOIN (
    GareLocalità
    INNER JOIN Staffette ON GareLocalità.IdGaraLocalità = Staffette.IdGaraLocalità
  ) ON Società.CodSocietà = Staffette.CodSocietà
WHERE
  (
    (
      (GareLocalità.IdLocalità) = [forms]![LocalitàDati]![IdLocalità]
    )
    AND (
      (Staffette.CodiceAtleta1) = "000000"
    )
  )
  OR (
    (
      (GareLocalità.IdLocalità) = [forms]![LocalitàDati]![IdLocalità]
    )
    AND (
      (Staffette.CodiceAtleta2) = "000000"
    )
  )
  OR (
    (
      (GareLocalità.IdLocalità) = [forms]![LocalitàDati]![IdLocalità]
    )
    AND (
      (Staffette.CodiceAtleta3) = "000000"
    )
  )
  OR (
    (
      (GareLocalità.IdLocalità) = [forms]![LocalitàDati]![IdLocalità]
    )
    AND (
      (Staffette.CodiceAtleta4) = "000000"
    )
  );
