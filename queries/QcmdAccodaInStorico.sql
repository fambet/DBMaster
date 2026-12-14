INSERT INTO StoricoGare (
  Stagione, DataGara, Località, Vasca,
  CodiceAtleta, Atleta, Sesso, Anno,
  CategoriaGara, CodSocietà, Società,
  Gara, Ore, Min, Sec, Cent, TempoGara,
  Punteggio, Piazzamento, PuntiTab,
  TipoCampionato
)
SELECT
  DLookUp("Stagione", "Stagione") AS Stagione,
  [LocalitàTurni].[DataI],
  [Località].[Località],
  [GareLocalità].[IdVasca] AS Vasca,
  [MeetingAtleti].[CodiceAtleta],
  [MeetingAtleti].[Atleta],
  [MeetingAtleti].[Sesso],
  [MeetingAtleti].[AnnoNascita],
  [Categorie].[Categoria],
  [Società].[CodSocietà],
  Format([Società]![Società], ">") AS Società,
  [GareLocalità].[IdGara] AS Gara,
  [MeetingIscrizioni].[OreG] AS Ore,
  [MeetingIscrizioni].[MinG] AS Min,
  [MeetingIscrizioni].[SecG] AS Sec,
  [MeetingIscrizioni].[CentG] AS Cent,
  Format([MinG], "00")& "." & Format([SecG], "00")& "." & Format([CentG], "00") AS TempoGara,
  [MeetingIscrizioni].[Punteggio],
  [MeetingIscrizioni].[Piazzamento],
  [MeetingIscrizioni].[PuntiTab],
  [Località].[TipoCampionato]
FROM
  Società
  INNER JOIN (
    LocalitàTurni
    INNER JOIN (
      MeetingIscritti
      INNER JOIN (
        (
          Località
          INNER JOIN GareLocalità ON [Località].[IdLocalità] = [GareLocalità].[IdLocalità]
        )
        INNER JOIN (
          (
            MeetingIscrizioni
            INNER JOIN MeetingAtleti ON [MeetingIscrizioni].[CodiceAtleta] = [MeetingAtleti].[CodiceAtleta]
          )
          INNER JOIN Categorie ON [MeetingAtleti].[AnnoNascita] = [Categorie].[AnnoNascita]
        ) ON [GareLocalità].[IdGaraLocalità] = [MeetingIscrizioni].[IdGaraLocalità]
      ) ON (
        [MeetingIscritti].[IdLocalità] = [MeetingIscrizioni].[IdLocalità]
      )
      AND (
        [MeetingIscritti].[CodiceAtleta] = [MeetingIscrizioni].[CodiceAtleta]
      )
    ) ON (
      [LocalitàTurni].[Turno] = [GareLocalità].[Turno]
    )
    AND (
      [LocalitàTurni].[IdLocalità] = [GareLocalità].[IdLocalità]
    )
  ) ON [Società].[CodSocietà] = [MeetingAtleti].[CodSocietà]
WHERE
  (
    (
      ([GareLocalità].[IdGara]) Not Like "austr*"
    )
    And (
      (
        [MeetingIscrizioni].[EsitoGara]
      ) = 1
    )
    And (
      ([MeetingIscritti].[FuoriGara]) = No
    )
    And (
      ([Località].[IdLocalità]) = [Forms]![TrasferisciDatiSuStorico]![Località]
    )
  );
