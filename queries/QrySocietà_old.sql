SELECT DISTINCTROW
  Società.CodSocietà,
  Società.IdSocietà,
  Società.Società AS Denominazione,
  Società.Indirizzo,
  Società.Telefono,
  Società.Fax,
  Società.Cap,
  Società.Città,
  Società.Responsabile,
  Società.Presso,
  Società.Regione,
  Società.RecapitoResp,
  Società.TelefonoResp,
  Società.FaxResp
FROM
  Società
ORDER BY
  Società.Società;
