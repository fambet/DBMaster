UPDATE
  StaffetteNomi
  INNER JOIN Società ON StaffetteNomi.Societa = Società.DescRicevuta
SET
  StaffetteNomi.CodSocietà = [Società]![CodSocietà];
