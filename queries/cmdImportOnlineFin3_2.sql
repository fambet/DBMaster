UPDATE
  (
    ImportOnlineNew
    INNER JOIN Società ON ImportOnlineNew.CodiceSocieta = Società.CodSocietà
  )
  INNER JOIN Regioni ON ImportOnlineNew.Regione = Regioni.Codice
SET
  Società.Società = [ImportOnlineNew]![Societa],
  Società.CodRegSocietà = [ImportOnlineNew]![Regione],
  Società.Regione = [ImportOnlineNew]![Regione],
  Società.DescRicevuta = [ImportOnlineNew]![Societa];
