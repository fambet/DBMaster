PARAMETERS [Forms!LocalitàDati!IdLocalità] Long;
TRANSFORM
  First(GareLocalità.IdGara) AS PrimoDiIdGara
SELECT
  Società.Società,
  MeetingAtleti.Atleta
FROM
  GareLocalità
  INNER JOIN (
    (
      (
        Società
        INNER JOIN MeetingAtleti ON Società.CodSocietà = MeetingAtleti.CodSocietà
      )
      INNER JOIN MeetingIscritti ON MeetingAtleti.CodiceAtleta = MeetingIscritti.CodiceAtleta
    )
    INNER JOIN MeetingIscrizioni ON (
      MeetingIscritti.CodiceAtleta = MeetingIscrizioni.CodiceAtleta
    )
    AND (
      MeetingIscritti.IdLocalità = MeetingIscrizioni.IdLocalità
    )
  ) ON GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
WHERE
  (
    (
      (GareLocalità.IdLocalità) = [forms]![LocalitàDati]![IdLocalità]
    )
  )
GROUP BY
  Società.Società,
  MeetingAtleti.Atleta
PIVOT
  "T " & [GareLocalità]![Turno];
