SELECT
  MeetingIscrizioni.IdGaraLocalità,
  MeetingAtleti.CodiceAtleta,
  MeetingAtleti.Sesso,
  Categorie.Categoria,
  MeetingIscrizioni.TempoGara,
  MeetingIscrizioni.Piazzamento,
  MeetingIscrizioni.PiazzAss
FROM
  Società
  INNER JOIN (
    (
      DescSesso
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
  ) ON Società.CodSocietà = MeetingAtleti.CodSocietà
WHERE
  (
    (
      (
        MeetingIscrizioni.IdGaraLocalità
      ) = [garaImp]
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
  MeetingIscrizioni.TempoGara;
