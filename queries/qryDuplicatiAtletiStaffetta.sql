SELECT
  Società.Società,
  MeetingAtleti.Atleta,
  MeetingAtleti.Sesso,
  GareLocalità.IdGara AS Staffetta,
  GareLocalità.Sesso AS SessoStaffetta
FROM
  (
    (
      Società
      INNER JOIN MeetingAtleti ON Società.CodSocietà = MeetingAtleti.CodSocietà
    )
    INNER JOIN qryDuplicatiStaffettaAtletiIscritti ON MeetingAtleti.CodiceAtleta = qryDuplicatiStaffettaAtletiIscritti.CodiceAtleta
  )
  INNER JOIN GareLocalità ON qryDuplicatiStaffettaAtletiIscritti.IdGaraLocalita = GareLocalità.IdGaraLocalità;
