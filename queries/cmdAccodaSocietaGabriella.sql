INSERT INTO Società (
  Società, CodFiscale, Regione, DescRicevuta,
  CodSocietà
)
SELECT
  SocietaGabriella.Societa,
  SocietaGabriella.CodFiscale,
  SocietaGabriella.Regione,
  SocietaGabriella.Societa,
  "Y" & [ID] AS CodSocieta
FROM
  SocietaGabriella
ORDER BY
  SocietaGabriella.Societa;
