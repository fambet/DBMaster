INSERT INTO z_AtletiStaffetta (IdGaraLocalità, CodiceAtleta)
SELECT
  Staffette.IdGaraLocalità,
  Staffette.CodiceAtleta1 AS CodiceAtleta
FROM
  Staffette
WHERE
  (
    (
      (Staffette.CodiceAtleta1) <> "000000"
    )
  );
