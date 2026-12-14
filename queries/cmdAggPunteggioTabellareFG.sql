UPDATE
  MeetingIscritti
  INNER JOIN (
    GareLocalità
    INNER JOIN (
      (
        MeetingIscrizioni
        INNER JOIN MeetingAtleti ON MeetingIscrizioni.CodiceAtleta = MeetingAtleti.CodiceAtleta
      )
      INNER JOIN Categorie ON (
        MeetingAtleti.AnnoNascita = Categorie.AnnoNascita
      )
      AND (
        MeetingAtleti.TipoAtleta = Categorie.TipoAtleta
      )
      AND (
        MeetingAtleti.Sesso = Categorie.Sesso
      )
    ) ON GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
  ) ON (
    MeetingIscritti.CodiceAtleta = MeetingIscrizioni.CodiceAtleta
  )
  AND (
    MeetingIscritti.IdLocalità = MeetingIscrizioni.IdLocalità
  )
SET
  MeetingIscrizioni.Punteggio = 0
WHERE
  (
    (
      (MeetingIscrizioni.FlagPunti) = True
    )
    AND (
      (MeetingIscrizioni.TempoGara) > 0
    )
    AND (
      (GareLocalità.IdLocalità) = [forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
    AND (
      (MeetingIscrizioni.GaraValida) = False
    )
  )
  OR (
    (
      (MeetingIscritti.FuoriGara) = True
    )
  );
