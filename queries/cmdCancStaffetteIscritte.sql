DELETE Staffette.*
FROM
  Staffette
  INNER JOIN RegistrazioniStaffetteTemp ON (
    Staffette.Registrazione = RegistrazioniStaffetteTemp.Registrazione
  )
  AND (
    Staffette.IdGaraLocalità = RegistrazioniStaffetteTemp.IdgaraLocalità
  );
