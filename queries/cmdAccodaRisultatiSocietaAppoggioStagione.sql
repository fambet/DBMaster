INSERT INTO RisultatiSocietaAppoggio (
  IdLocalità, CodSocietà, Società, Categoria,
  Punteggio, Turno, Oro, Argento, Bronzo,
  TipoGara, OrdinePunteggio, PuntiTab
)
SELECT
  Località.IdLocalità,
  MeetingAtleti.CodSocietà,
  Società.Società,
  Categorie.Categoria,
  MeetingIscrizioni.PuntiTab AS Punteggio,
  GareLocalità.Turno,
  IIf(
    [MeetingIscrizioni].[Piazzamento] = 1,
    1, 0
  ) AS Oro,
  IIf(
    [MeetingIscrizioni].[Piazzamento] = 2,
    1, 0
  ) AS Argento,
  IIf(
    [MeetingIscrizioni].[Piazzamento] = 3,
    1, 0
  ) AS Bronzo,
  1 AS TipoGara,
  "" AS OrdinePunteggio,
  MeetingIscrizioni.PuntiTab
FROM
  (
    Società
    INNER JOIN Regioni ON Società.Regione = Regioni.Codice
  )
  INNER JOIN (
    (
      Categorie
      INNER JOIN MeetingAtleti ON (
        Categorie.TipoAtleta = MeetingAtleti.TipoAtleta
      )
      AND (
        Categorie.Sesso = MeetingAtleti.Sesso
      )
      AND (
        Categorie.AnnoNascita = MeetingAtleti.AnnoNascita
      )
    )
    INNER JOIN (
      (
        Località
        INNER JOIN LocalitàTurni ON Località.IdLocalità = LocalitàTurni.IdLocalità
      )
      INNER JOIN (
        MeetingIscritti
        INNER JOIN (
          GareLocalità
          INNER JOIN MeetingIscrizioni ON GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
        ) ON (
          MeetingIscritti.IdLocalità = MeetingIscrizioni.IdLocalità
        )
        AND (
          MeetingIscritti.CodiceAtleta = MeetingIscrizioni.CodiceAtleta
        )
      ) ON (
        LocalitàTurni.Turno = GareLocalità.Turno
      )
      AND (
        LocalitàTurni.IdLocalità = GareLocalità.IdLocalità
      )
    ) ON MeetingAtleti.CodiceAtleta = MeetingIscritti.CodiceAtleta
  ) ON Società.CodSocietà = MeetingAtleti.CodSocietà
WHERE
  (
    (
      (MeetingIscrizioni.PuntiTab) > 0
    )
    AND (
      (Società.Regione) = "tos"
    )
    AND (
      (
        MeetingIscrizioni.PuntiValidiClSocietàPerformance
      ) = True
    )
    AND (
      (MeetingAtleti.TipoAtleta) = "M"
    )
  )
ORDER BY
  GareLocalità.Turno;
