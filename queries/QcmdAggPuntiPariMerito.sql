UPDATE
  MeetingIscritti
  INNER JOIN (
    GareLocalità
    INNER JOIN (
      Categorie
      INNER JOIN (
        MeetingIscrizioni
        INNER JOIN MeetingAtleti ON MeetingIscrizioni.CodiceAtleta = MeetingAtleti.CodiceAtleta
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
  ) ON (
    MeetingIscritti.IdLocalità = MeetingIscrizioni.IdLocalità
  )
  AND (
    MeetingIscritti.CodiceAtleta = MeetingIscrizioni.CodiceAtleta
  )
SET
  MeetingIscrizioni.Punteggio = [PunteggioImp]
WHERE
  (
    (
      (Categorie.Categoria) = [CategoriaImp]
    )
    AND (
      (MeetingAtleti.Sesso) = [SessoImp]
    )
    AND (
      (GareLocalità.Id) = [GaraImp]
    )
    AND (
      (MeetingIscrizioni.Piazzamento) = [PiazzamentoImp]
    )
  );
