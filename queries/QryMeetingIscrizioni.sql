SELECT
  MeetingIscritti.CodiceAtleta,
  MeetingAtleti.IdAtleta,
  MeetingAtleti.Atleta,
  DescCategorie.Categoria,
  MeetingAtleti.Sesso,
  MeetingAtleti.DataNascita,
  MeetingAtleti.AnnoNascita,
  MeetingAtleti.CodSocietà,
  Società.Società,
  DescCategorie.DescCategoria,
  Categorie.Età,
  MeetingIscritti.IdLocalità,
  MeetingIscritti.FuoriGara,
  TipoCampionato.TipoCampionato,
  Società.Regione,
  MeetingIscritti.Assente,
  MeetingIscritti.RecordCartellino,
  MeetingAtleti.TipoAtleta
FROM
  (
    DescCategorie
    INNER JOIN (
      Società
      INNER JOIN (
        Categorie
        INNER JOIN MeetingAtleti ON (
          Categorie.TipoAtleta = MeetingAtleti.TipoAtleta
        )
        AND (
          Categorie.AnnoNascita = MeetingAtleti.AnnoNascita
        )
        AND (
          Categorie.Sesso = MeetingAtleti.Sesso
        )
      ) ON Società.CodSocietà = MeetingAtleti.CodSocietà
    ) ON DescCategorie.Categoria = Categorie.Categoria
  )
  INNER JOIN (
    (
      Località
      INNER JOIN TipoCampionato ON Località.TipoCampionato = TipoCampionato.TipoCampionato
    )
    INNER JOIN MeetingIscritti ON Località.IdLocalità = MeetingIscritti.IdLocalità
  ) ON MeetingAtleti.CodiceAtleta = MeetingIscritti.CodiceAtleta
WHERE
  (
    (
      (MeetingIscritti.IdLocalità) = [Forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
  );
