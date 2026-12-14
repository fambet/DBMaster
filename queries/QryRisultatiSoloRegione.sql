SELECT
  GareLocalità.Id,
  MeetingIscrizioni.IdGaraLocalità,
  MeetingAtleti.Sesso,
  Categorie.Categoria,
  MeetingIscrizioni.TempoGara,
  MeetingIscrizioni.PiazzamentoRegione AS Piazzamento,
  MeetingIscrizioni.PiazzManuale
FROM
  Società
  INNER JOIN (
    (
      DescSesso
      INNER JOIN (
        Categorie
        INNER JOIN MeetingAtleti ON (
          Categorie.Sesso = MeetingAtleti.Sesso
        )
        AND (
          Categorie.TipoAtleta = MeetingAtleti.TipoAtleta
        )
        AND (
          Categorie.AnnoNascita = MeetingAtleti.AnnoNascita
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
  ) ON Società.CodSocietà = MeetingAtleti.CodSocietà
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
      (Società.Regione) = DLookUp("Regione", "ParametriLoc")
    )
  )
ORDER BY
  MeetingAtleti.Sesso,
  Categorie.Categoria,
  MeetingIscrizioni.TempoGara;
