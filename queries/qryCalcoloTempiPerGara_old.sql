SELECT
  GareLocalità.GaraNum AS N_G,
  GareLocalità.IdGara AS Gara,
  GareLocalità.Sesso,
  Località.NCorsie AS Partenti,
  Count(MeetingIscrizioni.CodiceAtleta) AS Iscritti,
  LocalitàTurni.InizioGare AS [Ora Inizio],
  qryCalcoloTempiPerGaraTMedio.TMedio,
  Località.Intervallo,
  - Int(- [Iscritti] / [Partenti]) AS Batterie,
  DateAdd(
    "d",
    0,
    ([TMedio] + [Intervallo]) * [Batterie] / 86400
  ) AS [Tempo Gara],
  DateAdd("d", 0, 0) AS [Tempo Progress],
  DateAdd("d", 0, 0) AS [Orario Fine]
FROM
  (
    Località
    INNER JOIN LocalitàTurni ON Località.IdLocalità = LocalitàTurni.IdLocalità
  )
  INNER JOIN (
    Distanze
    INNER JOIN (
      (
        (
          GareLocalità
          INNER JOIN Sesso ON GareLocalità.Sesso = Sesso.Sesso
        )
        INNER JOIN qryCalcoloTempiPerGaraTMedio ON GareLocalità.IdGaraLocalità = qryCalcoloTempiPerGaraTMedio.IdGaraLocalità
      )
      INNER JOIN MeetingIscrizioni ON GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
    ) ON Distanze.IdGara = GareLocalità.IdGara
  ) ON (
    LocalitàTurni.IdLocalità = GareLocalità.IdLocalità
  )
  AND (
    LocalitàTurni.Turno = GareLocalità.Turno
  )
WHERE
  (
    (
      (Località.IdLocalità) = [forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
  )
GROUP BY
  GareLocalità.GaraNum,
  GareLocalità.IdGara,
  GareLocalità.Sesso,
  Località.NCorsie,
  LocalitàTurni.InizioGare,
  qryCalcoloTempiPerGaraTMedio.TMedio,
  Località.Intervallo,
  GareLocalità.Turno
HAVING
  (
    (
      (GareLocalità.Turno) = [TurnoImp]
    )
  );
