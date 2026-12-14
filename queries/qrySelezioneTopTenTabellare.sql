SELECT
  MeetingAtleti.TipoAtleta,
  MeetingAtleti.Sesso,
  Società.Società,
  MeetingAtleti.Atleta,
  GareLocalità.IdGara AS Gara,
  MeetingIscrizioni.PuntiTab
FROM
  Società
  INNER JOIN (
    GareLocalità
    INNER JOIN (
      MeetingAtleti
      INNER JOIN MeetingIscrizioni ON MeetingAtleti.CodiceAtleta = MeetingIscrizioni.CodiceAtleta
    ) ON GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
  ) ON Società.CodSocietà = MeetingAtleti.CodSocietà
WHERE
  (
    (
      (MeetingIscrizioni.PuntiTab) > 0
    )
    AND (
      (
        MeetingIscrizioni.PuntiValidiClSocietà
      ) = True
    )
    AND (
      (GareLocalità.IdLocalità) = [forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
  );
