INSERT INTO AtletiIscrivibili (CodiceAtleta)
SELECT
  AtletiSoloStaffetta.CodiceAtleta
FROM
  AtletiSoloStaffetta
WHERE
  (
    (
      (AtletiSoloStaffetta.IdLocalità) = [forms]![LocalitàDati]![IdLocalità]
    )
  );
