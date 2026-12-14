INSERT INTO z_AtletiStaffetta (IdGaraLocalità, CodiceAtleta)
SELECT
  Staffette.IdGaraLocalità,
  Staffette.CodiceAtleta2 AS CodiceAtleta
FROM
  Staffette
WHERE
  (
    (
      (Staffette.CodiceAtleta2) <> "000000"
    )
  );
