INSERT INTO TopTen (
  IdLocalità, DescLocalità, Vasca, CodiceAtleta,
  Atleta, Società, AnnoNascita, Categoria,
  DescGara, TempoGara, TempogaraTxt,
  Piazzamento, Punteggio, Sesso, Primato
)
SELECT DISTINCTROW TOP 10
  Località.IdLocalità,
  Località.Descrizione AS DescLocalità,
  Vasca.Vasca,
  MeetingAtleti.CodiceAtleta,
  MeetingAtleti.Atleta,
  Società.Società,
  MeetingAtleti.AnnoNascita,
  Categorie.Categoria,
  Distanze.Descrizione AS DescGara,
  MeetingIscrizioni.TempoGara,
  Format([MinG], "00\.")& Format([SecG], "00\.")& Format([CentG], "00") AS TempogaraTxt,
  MeetingIscrizioni.Piazzamento,
  MeetingIscrizioni.PuntiTab,
  MeetingAtleti.Sesso,
  TipoPrimati.SiglaPrimato
FROM
  Vasca
  INNER JOIN (
    Distanze
    INNER JOIN (
      Società
      INNER JOIN (
        (
          Località
          INNER JOIN GareLocalità ON Località.IdLocalità = GareLocalità.IdLocalità
        )
        INNER JOIN (
          (
            Categorie
            INNER JOIN (
              MeetingAtleti
              INNER JOIN MeetingIscrizioni ON MeetingAtleti.CodiceAtleta = MeetingIscrizioni.CodiceAtleta
            ) ON (
              Categorie.AnnoNascita = MeetingAtleti.AnnoNascita
            )
            AND (
              Categorie.TipoAtleta = MeetingAtleti.TipoAtleta
            )
            AND (
              Categorie.Sesso = MeetingAtleti.Sesso
            )
          )
          LEFT JOIN TipoPrimati ON MeetingIscrizioni.Primato = TipoPrimati.IdPrimato
        ) ON GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
      ) ON Società.CodSocietà = MeetingAtleti.CodSocietà
    ) ON Distanze.IdGara = GareLocalità.IdGara
  ) ON Vasca.IdVasca = GareLocalità.IdVasca
WHERE
  (
    (
      (Località.IdLocalità) = [forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
    AND (
      (MeetingIscrizioni.PuntiTab) > 0
    )
    AND (
      (MeetingAtleti.Sesso) = "M"
    )
    AND (
      (GareLocalità.Turno) Like IIf(
        [Forms]![Inizio]![TurnoRifTopTen] = 0,
        "*", [Forms]![Inizio]![TurnoRifTopTen]
      )
    )
    AND (
      (MeetingAtleti.TipoAtleta) = "m"
    )
  )
ORDER BY
  MeetingIscrizioni.PuntiTab DESC;
