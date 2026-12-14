UPDATE
  Società
  INNER JOIN (
    GareLocalità
    INNER JOIN (
      Categorie
      INNER JOIN (
        MeetingAtleti
        INNER JOIN (
          MeetingIscrizioni
          INNER JOIN Punteggi ON (
            MeetingIscrizioni.IdLocalità = Punteggi.IdLocalità
          )
          AND (
            MeetingIscrizioni.Piazzamento = Punteggi.Graduatoria
          )
        ) ON MeetingAtleti.CodiceAtleta = MeetingIscrizioni.CodiceAtleta
      ) ON (
        Categorie.Sesso = MeetingAtleti.Sesso
      )
      AND (
        Categorie.TipoAtleta = MeetingAtleti.TipoAtleta
      )
      AND (
        Categorie.AnnoNascita = MeetingAtleti.AnnoNascita
      )
    ) ON GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
  ) ON Società.CodSocietà = MeetingAtleti.CodSocietà
SET
  MeetingIscrizioni.Punteggio = IIf(
    [MeetingAtleti]![TipoAtleta] = "M",
    [Punteggi]![Punteggio], [Punteggi]![Punteggio2]
  )
WHERE
  (
    (
      (Categorie.Categoria) Is Not Null
    )
    AND (
      (MeetingIscrizioni.EsitoGara) = 1
    )
    AND (
      (GareLocalità.Id) = [GaraImp]
    )
    AND (
      (MeetingIscrizioni.GaraValida) = True
    )
    AND (
      (MeetingIscrizioni.FlagPunti) = True
    )
    AND (
      (GareLocalità.FlagPunteggio) = True
    )
  );
