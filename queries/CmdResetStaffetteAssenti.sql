UPDATE
  GareLocalità
  INNER JOIN Staffette ON GareLocalità.IdGaraLocalità = Staffette.IdGaraLocalità
SET
  Staffette.Punteggio = 0,
  Staffette.Piazzamento = 99,
  Staffette.EsitoGara = 2,
  Staffette.SerieCrono = 0,
  Staffette.Corsia = 98,
  Staffette.Serie = 0,
  Staffette.Batteria = 0,
  Staffette.TempoStaffetta = 0,
  Staffette.MinG = 0,
  Staffette.SecG = 0,
  Staffette.CentG = 0,
  Staffette.MinG1 = 0,
  Staffette.MinG2 = 0,
  Staffette.MinG3 = 0,
  Staffette.MinG4 = 0,
  Staffette.SecG1 = 0,
  Staffette.SecG2 = 0,
  Staffette.SecG3 = 0,
  Staffette.SecG4 = 0,
  Staffette.CentG1 = 0,
  Staffette.CentG2 = 0,
  Staffette.CentG3 = 0,
  Staffette.CentG4 = 0,
  Staffette.Passaggio1 = 0,
  Staffette.Passaggio2 = 0,
  Staffette.Passaggio3 = 0
WHERE
  (
    (
      (Staffette.GaraAssente) = True
    )
    AND (
      (GareLocalità.IdLocalità) = [Forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
  );
