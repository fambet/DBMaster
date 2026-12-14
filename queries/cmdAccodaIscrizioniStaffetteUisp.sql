INSERT INTO Staffette (
  Sesso, CategoriaStaffetta, Min, Sec,
  Cent, CodSocietà, IdGaraLocalità,
  CodiceAtleta1, CodiceAtleta2, CodiceAtleta3,
  CodiceAtleta4
)
SELECT
  GareLocalità.Sesso,
  StaffetteNomi.Categoria,
  0 AS Min,
  0 AS Sec,
  0 AS Cent,
  StaffetteNomi.CodSocietà,
  GareLocalità.IdgaraLocalità,
  StaffetteNomi.CodiceAtleta1,
  StaffetteNomi.CodiceAtleta2,
  StaffetteNomi.CodiceAtleta3,
  StaffetteNomi.CodiceAtleta4
FROM
  (
    GareLocalità
    INNER JOIN StaffetteNomi ON (
      GareLocalità.IdGara = StaffetteNomi.Gara
    )
    AND (
      GareLocalità.Sesso = StaffetteNomi.Sesso
    )
  )
  INNER JOIN DescCategorie ON StaffetteNomi.Categoria = DescCategorie.Categoria
WHERE
  (
    (
      (GareLocalità.Livello) = "D"
      Or (GareLocalità.Livello) = "B"
    )
    AND (
      (GareLocalità.IdLocalità) = [forms]![ImpostaLocalitàmeeting]![CercaLocalità]
    )
  );
