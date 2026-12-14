INSERT INTO Classifiche1 (
  CodiceAtleta, Sesso, Atleta, AnnoNascita,
  Categoria, IdGara, Società, ClassificaPerAnno,
  TempoGara, Località, Data, Posizione,
  NumProve, Giovanissimi
)
SELECT
  MeetingAtleti.CodiceAtleta,
  MeetingAtleti.Sesso,
  MeetingAtleti.Atleta,
  MeetingAtleti.AnnoNascita,
  Categorie.Categoria,
  GareLocalità.IdGara,
  Società.Società,
  Categorie.ClassificaPerAnno,
  MeetingIscrizioni.TempoGara,
  Località.Località,
  Località.DataManifestazione AS Data,
  0 AS Posizione,
  0 AS NumProve,
  0 AS Giovanissimi
FROM
  Società
  INNER JOIN (
    GareLocalità
    INNER JOIN (
      (
        (
          MeetingAtleti
          INNER JOIN MeetingIscrizioni ON MeetingAtleti.CodiceAtleta = MeetingIscrizioni.CodiceAtleta
        )
        INNER JOIN Categorie ON (
          MeetingAtleti.TipoAtleta = Categorie.TipoAtleta
        )
        AND (
          MeetingAtleti.Sesso = Categorie.Sesso
        )
        AND (
          MeetingAtleti.AnnoNascita = Categorie.AnnoNascita
        )
      )
      INNER JOIN Località ON MeetingIscrizioni.IdLocalità = Località.IdLocalità
    ) ON GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
  ) ON Società.CodSocietà = MeetingAtleti.CodSocietà
WHERE
  (
    (
      (MeetingAtleti.TipoAtleta) = "A"
    )
  )
ORDER BY
  MeetingAtleti.Atleta;
