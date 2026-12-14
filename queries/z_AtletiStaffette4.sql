INSERT INTO z_AtletiStaffetta (IdGaraLocalità, CodiceAtleta)
SELECT
  Staffette.IdGaraLocalità,
  Staffette.CodiceAtleta4 AS CodiceAtleta
FROM
  Staffette
WHERE
  (
    (
      (Staffette.CodiceAtleta4) <> "000000"
    )
  );
