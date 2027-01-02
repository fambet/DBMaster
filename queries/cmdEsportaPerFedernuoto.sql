INSERT INTO EsportazioneCsv (
  Codice_gara, Categoria_gara_programma,
  Sesso_gara, Dall_Anno_nascita, All_Anno_nascita,
  Livello_gara, Codice_atleta, Cognome,
  Nome, Codice_società, Denominazione_società,
  Progressivo_società_staffetta,
  Progressivo_staffettista, Batteria,
  Corsia, Tempo_risultato, Cronometraggio,
  Status, Motivazione_squalifica,
  Tipo_risultato, Passaggio, Nome_manifestazione,
  Data_Gara, Ora_gara, Vasca, Luogo_gara,
  Piazzamento, Fuori_classifica, Punteggio_ottenuto,
  Registrazione, Staffetta, Numero_Cartellino
)
SELECT
  Distanze.CodiceFin AS Codice_gara,
  CategoriaFin.CategoriaFin AS CategoriaGara,
  [MeetingAtleti]![Sesso] AS Sesso_gara,
  "" AS AnnoDa,
  "" AS AnnoA,
  GareLocalità.Livello AS Livello_gara,
  MeetingAtleti.CodiceAtleta,
  MeetingAtleti.Cognome,
  MeetingAtleti.Nome,
  Società.CodSocietà,
  Società.Società,
  Null AS ProgressivoStaffetta,
  Null AS ProgressivoStaffettista,
  MeetingIscrizioni.SerieCrono AS Batteria,
  MeetingIscrizioni.Corsia,
  Format(
    Int([tempogara] / 60),
    "00"
  )& Format(
    Int([Tempogara]) Mod 60,
    "00"
  )& Format(
    (
      [TempoGara] - Int([TempoGara])
    ) * 100,
    "00"
  ) AS TempoRisultato,
  MeetingIscrizioni.TipoCrono AS Cronometraggio,
  DescrizioneValidità.SiglaFin AS Status,
  IIf(
    [MeetingIscrizioni]![EsitoGara] = 3
    And [MeetingIscrizioni]![CodiceSqualifica] > 0,
    [Squalifiche]![Sigla], ""
  ) AS Motivazione_squalifica,
  "R" AS TipoRisultato,
  Null AS Passaggio,
  Replace(
    Replace(
      [Località]![Descrizione],
      Chr(10),
      ""
    ),
    Chr(13),
    " "
  ) AS NomeManifestazione,
  Format([DataI], "yyyymmdd") AS DataGara,
  MeetingIscrizioni.OraGara,
  GareLocalità.IdVasca AS Vasca,
  Format([Località]![Località], ">") AS Località,
  MeetingIscrizioni.Piazzamento,
  IIf([GaraValida], "", "S") AS Fuori_classifica,
  MeetingIscrizioni.PuntiTab AS Punteggio_ottenuto,
  MeetingIscrizioni.Registrazione,
  0 AS Staffetta,
  Nz(
    [MeetingIscrizioni].[NumeroCartellino],
    ""
  ) AS Numero_cartellino
FROM
  (
    (
      (
        Società
        INNER JOIN (
          Categorie
          INNER JOIN MeetingAtleti ON (
            Categorie.Sesso = MeetingAtleti.Sesso
          )
          AND (
            Categorie.AnnoNascita = MeetingAtleti.AnnoNascita
          )
          AND (
            Categorie.TipoAtleta = MeetingAtleti.TipoAtleta
          )
        ) ON Società.CodSocietà = MeetingAtleti.CodSocietà
      )
      INNER JOIN CategoriaFin ON Categorie.Categoria = CategoriaFin.Categoria
    )
    INNER JOIN MeetingIscritti ON MeetingAtleti.CodiceAtleta = MeetingIscritti.CodiceAtleta
  )
  INNER JOIN (
    (
      Località
      INNER JOIN LocalitàTurni ON Località.IdLocalità = LocalitàTurni.IdLocalità
    )
    INNER JOIN (
      Distanze
      INNER JOIN (
        GareLocalità
        INNER JOIN (
          Squalifiche
          INNER JOIN (
            MeetingIscrizioni
            INNER JOIN DescrizioneValidità ON MeetingIscrizioni.EsitoGara = DescrizioneValidità.Opzione
          ) ON Squalifiche.CodiceSqualifica = MeetingIscrizioni.CodiceSqualifica
        ) ON GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
      ) ON Distanze.IdGara = GareLocalità.IdGara
    ) ON (
      LocalitàTurni.IdLocalità = GareLocalità.IdLocalità
    )
    AND (
      LocalitàTurni.Turno = GareLocalità.Turno
    )
  ) ON (
    MeetingIscritti.CodiceAtleta = MeetingIscrizioni.CodiceAtleta
  )
  AND (
    MeetingIscritti.IdLocalità = MeetingIscrizioni.IdLocalità
  )
WHERE
  (
    (
      (Distanze.CodiceFin) Is Not Null
    )
    AND (
      (MeetingAtleti.CodiceAtleta) <> Nz(
        DLookUp("CodiceFittizio", "DimCodici"),
        ""
      )
    )
    AND (
      (
        Len(
          Nz(
            [MeetingAtleti].[CodiceAtleta],
            ""
          )
        )
      ) Between 1
      And 12
    )
    AND (
      (
        UCase(
          Left(
            Nz(
              [MeetingAtleti].[CodiceAtleta],
              ""
            ),
            1
          )
        )
      ) Not In ("X", "Y")
    )
    AND (
      (GareLocalità.IdLocalità) = [forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
    AND (
      (GareLocalità.TrasferimentoFin) = True
    )
    AND (
      (MeetingIscritti.OnLine) = True
    )
  );
