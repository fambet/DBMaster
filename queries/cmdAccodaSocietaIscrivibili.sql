INSERT INTO SocietaIscrivibili (CodiceSocietà)
SELECT
  qrySocietaPartecipanti.CodSocietà
FROM
  qrySocietaPartecipanti;
