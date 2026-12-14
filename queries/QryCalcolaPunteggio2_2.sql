UPDATE
  GareLocalità
  INNER JOIN (
    Categorie
    INNER JOIN (
      MeetingIscrizioni
      INNER JOIN MeetingAtleti ON MeetingIscrizioni.CodiceAtleta = MeetingAtleti.CodiceAtleta
    ) ON (
      Categorie.AnnoNascita = MeetingAtleti.AnnoNascita
    )
    AND (
      Categorie.TipoAtleta = MeetingAtleti.TipoAtleta
    )
    AND (
      Categorie.Sesso = MeetingAtleti.Sesso
    )
  ) ON GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
SET
  MeetingIscrizioni.Punteggio2 = [PunteggioImp]
WHERE
  (
    (
      (MeetingIscrizioni.Piazzamento) >= [PiazzamentoImp]
    )
    AND (
      (MeetingIscrizioni.GaraValida) = Yes
    )
    AND (
      (MeetingIscrizioni.EsitoGara) = 1
    )
    AND (
      (GareLocalità.Id) = [GaraImp]
    )
    AND (
      (MeetingIscrizioni.FlagPunti) = True
    )
    AND (
      (MeetingAtleti.TipoAtleta) = "A"
    )
    AND (
      (GareLocalità.FlagPunteggio) = True
    )
  );
