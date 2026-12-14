UPDATE
  Staffette
SET
  Staffette.Punteggio = 0,
  Staffette.Piazzamento = 0
WHERE
  (
    (
      (Staffette.IdLocalità) = [Forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
  );
