SELECT
  GareLocalità.IdLocalità,
  Località.Descrizione AS DescLocalità,
  Società.CodSocietà AS CodiceSocietà,
  Società.Società AS Denominazione,
  LocalitàTurni.Turno,
  Società.Regione
FROM
  (
    Società
    INNER JOIN MeetingAtleti ON Società.CodSocietà = MeetingAtleti.CodSocietà
  )
  INNER JOIN (
    (
      Località
      INNER JOIN LocalitàTurni ON Località.IdLocalità = LocalitàTurni.IdLocalità
    )
    INNER JOIN (
      MeetingIscritti
      INNER JOIN (
        GareLocalità
        INNER JOIN MeetingIscrizioni ON GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
      ) ON (
        MeetingIscritti.IdLocalità = MeetingIscrizioni.IdLocalità
      )
      AND (
        MeetingIscritti.CodiceAtleta = MeetingIscrizioni.CodiceAtleta
      )
    ) ON (
      LocalitàTurni.Turno = GareLocalità.Turno
    )
    AND (
      LocalitàTurni.IdLocalità = GareLocalità.IdLocalità
    )
  ) ON MeetingAtleti.CodiceAtleta = MeetingIscritti.CodiceAtleta
GROUP BY
  GareLocalità.IdLocalità,
  Località.Descrizione,
  Società.CodSocietà,
  Società.Società,
  LocalitàTurni.Turno,
  Società.Regione
HAVING
  (
    (
      (GareLocalità.IdLocalità) = [forms]![ImpostaLocalitàMeeting]![Cercalocalità]
    )
    AND (
      (
        Count(MeetingAtleti.Atleta)
      ) > 0
    )
  );
UNION
SELECT
  Località.IdLocalità,
  Località.Descrizione AS DescLocalità,
  Staffette.CodSocietà AS CodiceSocietà,
  Società.Società AS Denominazione,
  GareLocalità.Turno,
  Società.Regione
FROM
  (
    Località
    INNER JOIN LocalitàTurni ON Località.IdLocalità = LocalitàTurni.IdLocalità
  )
  INNER JOIN (
    GareLocalità
    INNER JOIN (
      Società
      INNER JOIN Staffette ON Società.CodSocietà = Staffette.CodSocietà
    ) ON GareLocalità.IdGaraLocalità = Staffette.IdGaraLocalità
  ) ON (
    LocalitàTurni.Turno = GareLocalità.Turno
  )
  AND (
    LocalitàTurni.IdLocalità = GareLocalità.IdLocalità
  )
GROUP BY
  Località.IdLocalità,
  Località.Descrizione,
  Staffette.CodSocietà,
  Società.Società,
  GareLocalità.Turno,
  Società.Regione
HAVING
  (
    (
      (Località.IdLocalità) = [forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
    AND (
      (
        Count(Staffette.CodSocietà)
      ) > 0
    )
  );
