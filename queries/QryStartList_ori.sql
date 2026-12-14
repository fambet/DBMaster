SELECT
  GareLocalità.Turno,
  GareLocalità.GaraNum,
  [Distanze]![Descrizione] & " " & [Sesso]![DescSesso] AS DescGara,
  Left([MeetingAtleti]![Atleta], 25) AS Atleta,
  MeetingAtleti.Sesso,
  Left(
    [Desccategorie]![DescCategoria],
    4
  ) AS DescCategoria,
  Left([Società]![Società], 35) AS Società,
  MeetingIscrizioni.TempoIscrizione,
  0 AS OrdineCategoria,
  MeetingAtleti.Veterano
FROM
  (
    DescCategorie
    INNER JOIN (
      Società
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
      ) ON Società.CodSocietà = MeetingAtleti.CodSocietà
    ) ON DescCategorie.Categoria = Categorie.Categoria
  )
  INNER JOIN (
    Distanze
    INNER JOIN (
      Località
      INNER JOIN (
        MeetingIscritti
        INNER JOIN (
          (
            GareLocalità
            INNER JOIN Sesso ON GareLocalità.Sesso = Sesso.Sesso
          )
          INNER JOIN MeetingIscrizioni ON GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
        ) ON (
          MeetingIscritti.IdLocalità = MeetingIscrizioni.IdLocalità
        )
        AND (
          MeetingIscritti.CodiceAtleta = MeetingIscrizioni.CodiceAtleta
        )
      ) ON Località.IdLocalità = MeetingIscritti.IdLocalità
    ) ON Distanze.IdGara = GareLocalità.IdGara
  ) ON MeetingAtleti.CodiceAtleta = MeetingIscritti.CodiceAtleta
WHERE
  (
    (
      (Località.IdLocalità) = [Forms]![Impostalocalitàmeeting]![CercaLocalità]
    )
  )
ORDER BY
  GareLocalità.Turno,
  GareLocalità.GaraNum,
  GareLocalità.Sesso,
  IIf([min] = 0
  And [sec] = 0, 0, 1),
  MeetingIscrizioni.OrdineTempoIscrizione,
  MeetingAtleti.AnnoNascita DESC,
  MeetingAtleti.Atleta;
