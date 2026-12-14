SELECT
  MeetingIscrizioni.IdGaraLocalità,
  MeetingAtleti.CodiceAtleta,
  MeetingAtleti.Sesso,
  MeetingAtleti.GruppoCategoria,
  Categorie.Categoria,
  MeetingIscrizioni.TempoGara,
  MeetingIscrizioni.Piazzamento,
  MeetingIscrizioni.PiazzAss,
  MeetingIscrizioni.PiazzGruppoCat
FROM
  (
    DescSesso
    INNER JOIN (
      Società
      INNER JOIN (
        Categorie
        INNER JOIN MeetingAtleti ON (
          Categorie.AnnoNascita = MeetingAtleti.AnnoNascita
        )
        AND (
          Categorie.TipoAtleta = MeetingAtleti.TipoAtleta
        )
        AND (
          Categorie.Sesso = MeetingAtleti.Sesso
        )
      ) ON Società.CodSocietà = MeetingAtleti.CodSocietà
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
        MeetingIscritti.CodiceAtleta = MeetingIscrizioni.CodiceAtleta
      )
      AND (
        MeetingIscritti.IdLocalità = MeetingIscrizioni.IdLocalità
      )
    ) ON Distanze.IdGara = GareLocalità.IdGara
  ) ON MeetingAtleti.CodiceAtleta = MeetingIscritti.CodiceAtleta
WHERE
  (
    (
      (
        MeetingIscrizioni.IdGaraLocalità
      ) = [garaImp]
    )
    AND (
      (MeetingAtleti.GruppoCategoria) > 0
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
      (MeetingIscrizioni.PiazzManuale) = No
    )
  )
ORDER BY
  MeetingAtleti.Sesso,
  MeetingAtleti.GruppoCategoria,
  MeetingIscrizioni.TempoGara;
