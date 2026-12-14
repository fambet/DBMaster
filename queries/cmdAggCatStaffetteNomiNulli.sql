UPDATE
  StaffetteNomi
  INNER JOIN DescCategorie ON StaffetteNomi.Categoria = DescCategorie.DescCategoria2
SET
  StaffetteNomi.Categoria = [DescCategorie]![Categoria]
WHERE
  (
    (
      (StaffetteNomi.CodiceAtleta1) = "000000"
    )
  )
  OR (
    (
      (StaffetteNomi.CodiceAtleta2) = "000000"
    )
  )
  OR (
    (
      (StaffetteNomi.CodiceAtleta3) = "000000"
    )
  )
  OR (
    (
      (StaffetteNomi.CodiceAtleta4) = "000000"
    )
  );
