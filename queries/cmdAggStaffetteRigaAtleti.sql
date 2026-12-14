UPDATE
  Staffette
  INNER JOIN Temp_StaffettaRigaAtleti ON (
    Staffette.IdGaraLocalità = Temp_StaffettaRigaAtleti.IdGaraLocalità
  )
  AND (
    Staffette.Registrazione = Temp_StaffettaRigaAtleti.Registrazione
  )
SET
  Staffette.DescStaffettone = [Temp_StaffettaRigaAtleti]![descrizione],
  Staffette.DescRido = [Temp_StaffettaRigaAtleti]![descRido];
