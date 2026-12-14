UPDATE
  GareLocalità
  INNER JOIN MeetingIscrizioni ON GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
SET
  MeetingIscrizioni.Punteggio = IIf(
    [Forms]![LocalitàDati]![TipoPunteggio] = 1,
    0, [MeetingIscrizioni]![Punteggio]
  ),
  MeetingIscrizioni.PuntiTab = 0
WHERE
  (
    (
      (GareLocalità.IdLocalità) = [forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
  );
