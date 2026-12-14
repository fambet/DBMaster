UPDATE
  GareLocalità
  INNER JOIN Staffette ON GareLocalità.IdGaraLocalità = Staffette.IdGaraLocalità
SET
  Staffette.Punteggio = IIf(
    [Forms]![LocalitàDati]![TipoPunteggio] = 1,
    0, [Staffette]![Punteggio]
  ),
  Staffette.PuntiTab = 0
WHERE
  (
    (
      (GareLocalità.IdLocalità) = [forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
  );
