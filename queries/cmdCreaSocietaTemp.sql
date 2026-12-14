SELECT
  Società.CodSocietà,
  Società.Società,
  Società.Indirizzo,
  Società.Telefono1,
  Società.Telefono2,
  Società.Fax,
  Società.Email,
  Società.Cap,
  Società.Città,
  Società.Regione,
  Società.IntestazioneRicevute,
  Società.CodSocietàOld,
  Società.CodRegSocietà,
  Società.CodProgrSocietà,
  Società.DescRicevuta INTO SocietaTemp
FROM
  Società
WHERE
  (
    (
      (Società.CodSocietà) Like "X*"
      Or (Società.CodSocietà) = "000000"
    )
  );
