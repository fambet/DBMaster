SELECT
  GareLocalità.Id,
  GareLocalità.Sesso,
  Categorie.Categoria,
  MeetingIscrizioni.Piazzamento,
  Count(MeetingIscrizioni.CodiceAtleta) AS PariMerito
FROM
  Società
  INNER JOIN (
    MeetingIscritti
    INNER JOIN (
      (
        GareLocalità
        INNER JOIN Località ON GareLocalità.IdLocalità = Località.IdLocalità
      )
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
    ) ON (
      MeetingIscritti.CodiceAtleta = MeetingIscrizioni.CodiceAtleta
    )
    AND (
      MeetingIscritti.IdLocalità = MeetingIscrizioni.IdLocalità
    )
  ) ON Società.CodSocietà = MeetingAtleti.CodSocietà
WHERE
  (
    (
      (MeetingIscrizioni.Punteggio) > 1
    )
    AND (
      (Società.Regione) = IIf(
        [Località]![TipoCampionato] <> 1,
        [Società]![Regione], "Tos"
      )
    )
  )
GROUP BY
  GareLocalità.Id,
  GareLocalità.Sesso,
  Categorie.Categoria,
  MeetingIscrizioni.Piazzamento
HAVING
  (
    (
      (GareLocalità.Id) = [GaraImp]
    )
    AND (
      (Categorie.Categoria) Is Not Null
    )
    AND (
      (
        Count(MeetingIscrizioni.CodiceAtleta)
      ) > 1
    )
  );
