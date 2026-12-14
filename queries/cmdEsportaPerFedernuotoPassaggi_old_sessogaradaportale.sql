INSERT INTO EsportazioneCsv (
  Codice_gara, Categoria_gara_programma,
  Sesso_gara, Dall_Anno_nascita, All_Anno_nascita,
  Livello_gara, Codice_atleta, Cognome,
  Nome, Codice_società, Deominazione_società,
  Progressivo_società_staffetta,
  Progressivo_staffettista, Batteria,
  Corsia, Tempo_risultato, Cronometraggio,
  Status, Tipo_risultato, Passaggio,
  Nome_manifestazione, Data_Gara,
  Ora_gara, Vasca, Luogo_gara, Piazzamento,
  Fuori_classifica, Registrazione,
  Numero_Cartellino
)
SELECT
  Distanze.CodiceFin AS CodiceGara,
  CategoriaFin.CategoriaFin AS CategoriaGara,
  IIf(
    [MeetingIscrizioni]![SessoGaraPFin] <> "",
    [MeetingIscrizioni]![SessoGaraPFin],
    [MeetingAtleti]![Sesso]
  ) AS Sesso_gara,
  "" AS AnnoDa,
  "" AS AnnoA,
  GareLocalità.Livello AS LivelloGara,
  IIf(
    Len([MeetingAtleti].[CodiceAtleta]) = 9
    And Not IsNumeric([MeetingAtleti].[CodiceAtleta]),
    Mid(
      [MeetingAtleti].[CodiceAtleta],
      4
    ),
    [MeetingAtleti].[CodiceAtleta]
  ) AS CodProgAtleta,
  MeetingAtleti.Cognome,
  MeetingAtleti.Nome,
  Società.CodProgrSocietà,
  Società.Società,
  Null AS ProgressivoStaffetta,
  Null AS ProgressivoStaffettista,
  MeetingIscrizioni.SerieCrono AS Batteria,
  MeetingIscrizioni.Corsia,
  Left(Passaggi!tempo, 2)& Mid(Passaggi!Tempo, 4, 2)& Right(Passaggi!Tempo, 2) AS TempoRisultato,
  GareLocalità.TipoCrono AS Cronometraggio,
  IIf(
    [Passaggi]![Squalifica] = 0, "_", "S"
  ) AS Status,
  "P" AS TipoRisultato,
  Passaggi!Distanza AS Passaggio,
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
  Format(Località!Località, ">") AS Località,
  MeetingIscrizioni.Piazzamento,
  IIf([GaraValida], "", "S") AS Fuori_classifica,
  MeetingIscrizioni.Registrazione,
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
          (
            MeetingIscrizioni
            INNER JOIN DescrizioneValidità ON MeetingIscrizioni.EsitoGara = DescrizioneValidità.Opzione
          )
          INNER JOIN Passaggi ON (
            MeetingIscrizioni.CodiceAtleta = Passaggi.CodiceAtleta
          )
          AND (
            MeetingIscrizioni.IdGaraLocalità = Passaggi.IdGaraLocalità
          )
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
      Len(
        Nz(
          [MeetingAtleti].[CodiceAtleta],
          ""
        )
      ) Between 1
      And 12
      And UCase(
        Left(
          Nz(
            [MeetingAtleti].[CodiceAtleta],
            ""
          ),
          1
        )
      ) Not In ("X", "Y")
      And [MeetingAtleti].[CodiceAtleta] <> Nz(
        DLookUp("CodiceFittizio", "DimCodici"),
        ""
      )
    )
    AND (
      (GareLocalità.IdLocalità) = [forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
    AND (
      (GareLocalità.TrasferimentoFin) = True
    )
    AND (
      (GareLocalità.Turno) = IIf(
        [forms]![Inizio]![TurnoEspCsv] > 0,
        [forms]![Inizio]![TurnoEspCsv],
        [GareLocalità]![Turno]
      )
    )
    AND (
      (MeetingIscritti.OnLine) = True
    )
  );
