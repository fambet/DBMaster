SELECT
  GareLocalità.Id,
  MeetingIscrizioni.IdGaraLocalità,
  MeetingAtleti.Sesso,
  Categorie.Categoria,
  MeetingIscrizioni.TempoGara,
  MeetingIscrizioni.Piazzamento,
  MeetingIscrizioni.PiazzManuale,
  Categorie.TipoAtleta,
  Categorie.AnnoNascita
FROM
  (
    DescSesso
    INNER JOIN (
      Categorie
      INNER JOIN (
        Società
        INNER JOIN MeetingAtleti ON Società.CodSocietà = MeetingAtleti.CodSocietà
      ) ON (
        Categorie.AnnoNascita = MeetingAtleti.AnnoNascita
      )
      AND (
        Categorie.Sesso = MeetingAtleti.Sesso
      )
      AND (
        Categorie.TipoAtleta = MeetingAtleti.TipoAtleta
      )
    ) ON DescSesso.Sesso = MeetingAtleti.Sesso
  )
  INNER JOIN (
    Distanze
    INNER JOIN (
      MeetingIscritti
      INNER JOIN (
        (
          Località
          INNER JOIN GareLocalità ON Località.IdLocalità = GareLocalità.IdLocalità
        )
        INNER JOIN MeetingIscrizioni ON GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
      ) ON (
        MeetingIscritti.IdLocalità = MeetingIscrizioni.IdLocalità
      )
      AND (
        MeetingIscritti.CodiceAtleta = MeetingIscrizioni.CodiceAtleta
      )
    ) ON Distanze.IdGara = GareLocalità.IdGara
  ) ON MeetingAtleti.CodiceAtleta = MeetingIscritti.CodiceAtleta
WHERE
  (
    (
      (GareLocalità.Id) = [GaraImp]
    )
    AND (
      (MeetingIscrizioni.EsitoGara) = 1
    )
    AND (
      (MeetingIscritti.FuoriGara) = No
    )
    AND (
      (MeetingIscrizioni.GaraValida) = Yes
    )
    AND (
      (Società.Regione) = IIf(
        [Località]![TipoCampionato] <> 1,
        [Società]![Regione],
        DLookUp("Regione", "ParametriLoc")
      )
    )
  )
ORDER BY
  MeetingAtleti.Sesso,
  Categorie.Categoria,
  MeetingIscrizioni.TempoGara;
