SELECT
  QryRisultati.IdLocalità,
  QryRisultati.CodSocietà,
  QryRisultati.Società,
  QryRisultati.Categoria,
  QryRisultati.Punteggio,
  QryRisultati.Turno,
  IIf(
    [QryRisultati].[Piazzamento] = 1,
    1, 0
  ) AS Oro,
  IIf(
    [QryRisultati].[Piazzamento] = 2,
    1, 0
  ) AS Argento,
  IIf(
    [QryRisultati].[Piazzamento] = 3,
    1, 0
  ) AS Bronzo,
  1 AS TipoGara,
  0 AS OrdinePunteggio,
  Format(
    [QryRisultati].[PuntiTab], "Fixed"
  ) AS PuntiTab,
  "M" as TipoAtleti
FROM
  QryRisultati
WHERE
  QryRisultati.CodSocietà <> DLookUp("CodiceFittizio", "DimCodici")
  AND QryRisultati.EsitoGara = 1
  AND QryRisultati.TipoAtleta = "M"
  AND QryRisultati.PuntiValidiClSocietà = True;
UNION ALL
SELECT
  MeetingStaffette.IdLocalità,
  MeetingStaffette.CodSocietà,
  MeetingStaffette.Società,
  MeetingStaffette.CategoriaStaffetta AS Categoria,
  MeetingStaffette.Punteggio,
  MeetingStaffette.Turno,
  IIf(
    [MeetingStaffette].[Piazzamento] = 1,
    1, 0
  ) AS Oro,
  IIf(
    [MeetingStaffette].[Piazzamento] = 2,
    1, 0
  ) AS Argento,
  IIf(
    [MeetingStaffette].[Piazzamento] = 3,
    1, 0
  ) AS Bronzo,
  2 AS TipoGara,
  0 AS OrdinePunteggio,
  Format(
    [MeetingStaffette].[PuntiTab], "Fixed"
  ) AS PuntiTab,
  "M" as TipoAtleti
FROM
  MeetingStaffette
WHERE
  (
    (
      (MeetingStaffette.CodSocietà) <> DLookUp("CodiceFittizio", "DimCodici")
    )
    AND (
      (MeetingStaffette.EsitoGara) = 1
    )
    AND (
      (MeetingStaffette.TipoAtleta) = "M"
    )
  );
UNION ALL
SELECT
  Combinata.IdLocalità,
  Società.CodSocietà,
  Società.Società,
  Categorie.Categoria,
  Combinata.PunteggioCombinata AS Punteggio,
  1 AS Turno,
  IIf(
    [PunteggioCombinata] > 0,
    IIf(
      [Combinata].[ClCombinata] = 1, 1, 0
    ),
    0
  ) AS Oro,
  IIf(
    [PunteggioCombinata] > 0,
    IIf(
      [Combinata].[ClCombinata] = 2, 1, 0
    ),
    0
  ) AS Argento,
  IIf(
    [PunteggioCombinata] > 0,
    IIf(
      [Combinata].[ClCombinata] = 3, 1, 0
    ),
    0
  ) AS Bronzo,
  3 AS TipoGara,
  0 AS OrdinePunteggio,
  0 AS PuntiTab,
  "M" as TipoAtleti
FROM
  Società
  INNER JOIN (
    MeetingIscritti
    INNER JOIN (
      (
        MeetingAtleti
        INNER JOIN Categorie ON (
          MeetingAtleti.Sesso = Categorie.Sesso
        )
        AND (
          MeetingAtleti.TipoAtleta = Categorie.TipoAtleta
        )
        AND (
          MeetingAtleti.AnnoNascita = Categorie.AnnoNascita
        )
      )
      INNER JOIN Combinata ON MeetingAtleti.CodiceAtleta = Combinata.CodiceAtleta
    ) ON (
      MeetingIscritti.IdLocalità = Combinata.IdLocalità
    )
    AND (
      MeetingIscritti.CodiceAtleta = Combinata.CodiceAtleta
    )
  ) ON Società.CodSocietà = MeetingAtleti.CodSocietà
WHERE
  (
    (
      (Combinata.IdLocalità) = [forms]![ImpostaLocalitàmeeting]![CercaLocalità]
    )
    AND (
      (Società.CodSocietà) <> DLookUp("CodiceFittizio", "DimCodici")
    )
    AND (
      (MeetingAtleti.TipoAtleta) = "M"
    )
  );
