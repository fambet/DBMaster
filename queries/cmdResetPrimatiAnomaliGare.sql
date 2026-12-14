UPDATE
  GareLocalità
  INNER JOIN (
    (
      MeetingIscrizioni
      INNER JOIN MeetingAtleti ON MeetingIscrizioni.CodiceAtleta = MeetingAtleti.CodiceAtleta
    )
    INNER JOIN Categorie ON (
      MeetingAtleti.Sesso = Categorie.Sesso
    )
    AND (
      MeetingAtleti.TipoAtleta = Categorie.TipoAtleta
    )
    AND (
      MeetingAtleti.AnnoNascita = Categorie.AnnoNascita
    )
  ) ON GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
SET
  MeetingIscrizioni.Primato = 0
WHERE
  (
    (
      (MeetingIscrizioni.Primato) > 0
    )
    AND (
      (MeetingIscrizioni.Piazzamento) <> 1
    )
    AND (
      (MeetingIscrizioni.GaraValida) = True
    )
    AND (
      (GareLocalità.IdLocalità) = [forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
  )
  OR (
    (
      (MeetingIscrizioni.Primato) > 0
    )
    AND (
      (
        IIf(
          [MeetingAtleti]![TipoAtleta] = "M",
          nz(
            CInt([Categorie]![Categoria]),
            0
          ),
          -1
        )
      ) < IIf(
        [Forms]![Inizio]![Comitato] = "Fin",
        25, 0
      )
    )
    AND (
      (GareLocalità.IdLocalità) = [forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
  );
