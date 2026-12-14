UPDATE
  Società
  INNER JOIN (
    (
      Località
      INNER JOIN GareLocalità ON Località.IdLocalità = GareLocalità.IdLocalità
    )
    INNER JOIN (
      MeetingAtleti
      INNER JOIN MeetingIscrizioni ON MeetingAtleti.CodiceAtleta = MeetingIscrizioni.CodiceAtleta
    ) ON GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
  ) ON Società.CodSocietà = MeetingAtleti.CodSocietà
SET
  MeetingIscrizioni.GaraValida = True
WHERE
  (
    (
      (MeetingIscrizioni.GaraValida) = False
    )
    AND (
      (Società.Regione) <> [forms]![Parametri]![Regione]
    )
    AND (
      (Località.IdLocalità) = [forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
  );
