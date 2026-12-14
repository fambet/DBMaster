UPDATE
  StaffetteResetRecordAnomali
  INNER JOIN Staffette ON (
    StaffetteResetRecordAnomali.IdGaraLocalità = Staffette.IdGaraLocalità
  )
  AND (
    StaffetteResetRecordAnomali.CategoriaStaffetta = Staffette.CategoriaStaffetta
  )
SET
  Staffette.Primato = 0
WHERE
  (
    (
      (Staffette.Primato) > 0
    )
    AND (
      (Staffette.Piazzamento) > 1
    )
  );
