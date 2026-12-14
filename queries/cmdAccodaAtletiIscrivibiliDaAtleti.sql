INSERT INTO AtletiIscrivibili (CodiceAtleta)
SELECT
  MeetingAtleti.CodiceAtleta
FROM
  MeetingAtleti
  INNER JOIN qrySocietaPartecipanti ON MeetingAtleti.CodSocietà = qrySocietaPartecipanti.CodSocietà;
