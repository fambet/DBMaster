INSERT INTO z_AtletiStaffetta (IdGaraLocalità, CodiceAtleta)
SELECT
  Staffette.IdGaraLocalità,
  Staffette.CodiceAtleta3 AS CodiceAtleta
FROM
  Staffette
WHERE
  (
    (
      (Staffette.CodiceAtleta3) <> "000000"
    )
  );
