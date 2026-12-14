SELECT DISTINCT
  GareLocalità.Turno,
  MeetingAtleti.CodiceAtleta,
  MeetingAtleti.Atleta,
  Categorie.Categoria,
  MeetingAtleti.Sesso,
  Società.Società,
  MeetingAtleti.CodSocietà,
  GareLocalità.IdVasca,
  MeetingAtleti.AnnoNascita,
  IIf(
    [Categorie]![TipoAtleta] = "A", "Agonisti",
    "Master"
  ) AS TipoAtleta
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
          Categorie.Sesso = MeetingAtleti.Sesso
        )
        AND (
          Categorie.TipoAtleta = MeetingAtleti.TipoAtleta
        )
      ) ON DescSesso.Sesso = MeetingAtleti.Sesso
    )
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
    ) ON MeetingAtleti.CodiceAtleta = MeetingIscritti.CodiceAtleta
  ) ON Società.CodSocietà = MeetingAtleti.CodSocietà
WHERE
  (
    (
      (Località.IdLocalità) = [Forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
  );
