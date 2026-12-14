SELECT DISTINCTROW
  MeetingAtleti.CodiceAtleta,
  MeetingAtleti.Sesso,
  GareLocalità.IdGaraLocalità
FROM
  GareLocalità
  INNER JOIN (
    MeetingAtleti
    INNER JOIN MeetingIscrizioni ON MeetingAtleti.CodiceAtleta = MeetingIscrizioni.CodiceAtleta
  ) ON GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
WHERE
  (
    (
      (MeetingIscrizioni.EsitoGara) = 1
    )
    AND (
      (MeetingAtleti.Veterano) = Yes
    )
  );
