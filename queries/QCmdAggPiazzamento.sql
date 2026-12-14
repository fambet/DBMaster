UPDATE DISTINCTROW
  GareLocalità
  INNER JOIN Staffette ON GareLocalità.IdGaraLocalità = Staffette.IdGaraLocalità
SET
  Staffette.PuntiTab = 0,
  Staffette.Punteggio = 0,
  Staffette.Piazzamento = 99
WHERE
  (
    (
      (Staffette.Valida) = No
    )
    AND (
      (GareLocalità.Turno) = [Forms]![ImpostaLocalitàmeeting]![Turno]
    )
    AND (
      (GareLocalità.IdLocalità) = [Forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
  )
  OR (
    (
      (Staffette.EsitoGara) > 1
    )
  );
