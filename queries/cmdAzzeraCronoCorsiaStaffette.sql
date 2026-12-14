UPDATE
  GareLocalità
  INNER JOIN Staffette ON GareLocalità.IdGaraLocalità = Staffette.IdGaraLocalità
SET
  Staffette.Corsia = 98,
  Staffette.Serie = 0,
  Staffette.SerieCrono = 0,
  Staffette.AssegnaCorsia = False
WHERE
  (
    (
      (GareLocalità.IdLocalità) = [forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
    AND (
      (Staffette.EsitoGara) <> 1
    )
    AND (
      (GareLocalità.Turno) > [Forms]![Inizio]![Parametro1]
    )
  );
