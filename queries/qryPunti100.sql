SELECT
  GareLocalità.Turno,
  MeetingAtleti.Atleta,
  MeetingAtleti.Sesso,
  Società.Società,
  GareLocalità.IdGara AS Gara,
  MeetingIscrizioni.PuntiTab,
  Format([PuntiTab], "Fixed") - Int([puntiTab]) AS Scarto
FROM
  GareLocalità
  INNER JOIN (
    (
      MeetingIscrizioni
      INNER JOIN MeetingAtleti ON MeetingIscrizioni.CodiceAtleta = MeetingAtleti.CodiceAtleta
    )
    INNER JOIN Società ON MeetingAtleti.CodSocietà = Società.CodSocietà
  ) ON GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
WHERE
  (
    (
      (MeetingIscrizioni.PuntiTab) > 0
    )
    AND (
      (
        Int([puntiTab]) Mod 100
      ) < 1
    )
    AND (
      (GareLocalità.IdLocalità) = [forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
  )
ORDER BY
  GareLocalità.Turno,
  Int([puntiTab]) Mod 100,
  [PuntiTab] - Int([puntiTab]);
