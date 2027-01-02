INSERT INTO CombinataDettaglio (
  IdGaraLocalità, Categoria, IdLocalità,
  CodiceAtleta, IdCombinata, IdGara,
  OreG, MinG, SecG, CentG, TempoGara,
  EsitoGara
)
SELECT
  MeetingIscrizioni.IdGaraLocalità,
  Categorie.Categoria,
  MeetingIscrizioni.IdLocalità,
  MeetingIscrizioni.CodiceAtleta,
  MeetingIscrizioni.IdCombinata,
  GareLocalità.IdGara,
  MeetingIscrizioni.OreG,
  MeetingIscrizioni.MinG,
  MeetingIscrizioni.SecG,
  MeetingIscrizioni.CentG,
  MeetingIscrizioni.TempoGara,
  IIf(
    [MeetingIscrizioni]![EsitoGara] = 3
    And [MeetingIscrizioni]![CodiceSqualifica] = 9,
    4, [MeetingIscrizioni]![EsitoGara]
  ) AS EsitoCombinata
FROM
  GareLocalità
  INNER JOIN (
    Categorie
    INNER JOIN (
      (
        MeetingIscrizioni
        LEFT JOIN CodiciAtletaDaCancTemp ON MeetingIscrizioni.CodiceAtleta = CodiciAtletaDaCancTemp.CodiceAtleta
      )
      INNER JOIN MeetingAtleti ON MeetingIscrizioni.CodiceAtleta = MeetingAtleti.CodiceAtleta
    ) ON (
      Categorie.TipoAtleta = MeetingAtleti.TipoAtleta
    )
    AND (
      Categorie.Sesso = MeetingAtleti.Sesso
    )
    AND (
      MeetingAtleti.AnnoNascita = Categorie.AnnoNascita
    )
  ) ON GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
WHERE
  (
    (
      (MeetingIscrizioni.IdLocalità) = [forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
    AND (
      (MeetingIscrizioni.IdCombinata) > 0
    )
    AND (
      (
        CodiciAtletaDaCancTemp.CodiceAtleta
      ) Is Null
    )
  );
