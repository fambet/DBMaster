UPDATE
  (
    Località
    INNER JOIN GareLocalità ON Località.IdLocalità = GareLocalità.IdLocalità
  )
  INNER JOIN (
    Società
    INNER JOIN (
      MeetingAtleti
      INNER JOIN MeetingIscrizioni ON MeetingAtleti.CodiceAtleta = MeetingIscrizioni.CodiceAtleta
    ) ON Società.CodSocietà = MeetingAtleti.CodSocietà
  ) ON GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
SET
  MeetingIscrizioni.GaraValida = False,
  MeetingIscrizioni.Punteggio = 0,
  MeetingIscrizioni.Piazzamento = 0,
  MeetingIscrizioni.PiazzManuale = 0
WHERE
  (
    (
      (Società.Regione) <> [forms]![Parametri]![Regione]
    )
    AND (
      (Località.TipoCampionato) = 2
    )
    AND (
      (Località.IdLocalità) = [forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
  );
