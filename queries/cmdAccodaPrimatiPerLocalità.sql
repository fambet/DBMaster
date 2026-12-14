INSERT INTO PrimatiPerLocalita (
  CodiceAtleta, Atleta, IdVasca, Categoria,
  Sesso, SessoGara, Società, IdGara,
  OreG1, MinG1, SecG1, CentG1, TempoGaraTxt,
  AnnoNascita, IdLocalità, DescLocalità,
  IdPrimato, DescPrimatoTxt, TempoPrec,
  OrePrec, MinPrec, SecPrec, CentPrec
)
SELECT
  IIf(
    (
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
    ),
    [MeetingAtleti]![CodiceAtleta],
    ""
  ) AS CodiceAtleta,
  MeetingAtleti.Atleta,
  GareLocalità.IdVasca,
  DescCategorie.DescCategoria AS Categoria,
  MeetingAtleti.Sesso,
  GareLocalità.Sesso AS SessoGara,
  Società.Società,
  GareLocalità.IdGara,
  Format(
    Int([TempoGara] / 3600),
    "0"
  ) AS OreG1,
  Format(
    Int(
      ([tempogara] - [oreg1] * 3600) / 60
    ),
    "00"
  ) AS MinG1,
  Format(
    Int(
      [Tempogara] - [oreg1] * 3600 - [ming1] * 60
    ),
    "00"
  ) AS SecG1,
  Format(
    (
      [TempoGara] - Int([TempoGara])
    ) * 100,
    "00"
  ) AS CentG1,
  IIf(
    [TempoGara] >= 3600, [OreG1] & " " & [MinG1] & " " & [SecG1] & " " & [CentG1],
    [MinG1] & " " & [SecG1] & " " & [CentG1]
  ) AS TempoGaraTxt,
  MeetingAtleti.AnnoNascita,
  Località.IdLocalità,
  Località.Descrizione AS DescLocalità,
  TipoPrimati.IdPrimato,
  [DescPrimato] & " (M" & [PrimatoCat] & ")" AS DescPrimatoTxt,
  IIf(
    [PrimatoPrec] >= 3600, [OrePrec] & " " & [MinPrec] & " " & [SecPrec] & " " & [CentPrec],
    [MinPrec] & " " & [SecPrec] & " " & [CentPrec]
  ) AS TempoPrec,
  Format(
    Int([PrimatoPrec] / 3600),
    "0"
  ) AS OrePrec,
  Format(
    Int(
      ([PrimatoPrec] - [orePrec] * 3600) / 60
    ),
    "00"
  ) AS MinPrec,
  Format(
    Int(
      [PrimatoPrec] - [orePrec] * 3600 - [minPrec] * 60
    ),
    "00"
  ) AS SecPrec,
  Format(
    (
      [PrimatoPrec] - Int([PrimatoPrec])
    ) * 100,
    "00"
  ) AS CentPrec
FROM
  (
    DescCategorie
    INNER JOIN (
      Società
      INNER JOIN (
        Categorie
        INNER JOIN MeetingAtleti ON (
          Categorie.Sesso = MeetingAtleti.Sesso
        )
        AND (
          Categorie.TipoAtleta = MeetingAtleti.TipoAtleta
        )
        AND (
          Categorie.AnnoNascita = MeetingAtleti.AnnoNascita
        )
      ) ON Società.CodSocietà = MeetingAtleti.CodSocietà
    ) ON DescCategorie.Categoria = Categorie.Categoria
  )
  INNER JOIN (
    (
      Località
      INNER JOIN LocalitàTurni ON Località.IdLocalità = LocalitàTurni.IdLocalità
    )
    INNER JOIN (
      Distanze
      INNER JOIN (
        MeetingIscritti
        INNER JOIN (
          GareLocalità
          INNER JOIN (
            MeetingIscrizioni
            INNER JOIN TipoPrimati ON MeetingIscrizioni.Primato = TipoPrimati.IdPrimato
          ) ON GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
        ) ON (
          MeetingIscritti.IdLocalità = MeetingIscrizioni.IdLocalità
        )
        AND (
          MeetingIscritti.CodiceAtleta = MeetingIscrizioni.CodiceAtleta
        )
      ) ON Distanze.IdGara = GareLocalità.IdGara
    ) ON (
      LocalitàTurni.Turno = GareLocalità.Turno
    )
    AND (
      LocalitàTurni.IdLocalità = GareLocalità.IdLocalità
    )
  ) ON MeetingAtleti.CodiceAtleta = MeetingIscritti.CodiceAtleta
WHERE
  (
    (
      (Località.IdLocalità) = [Forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
    AND (
      (TipoPrimati.IdPrimato) > 0
      And (TipoPrimati.IdPrimato) < 10
    )
  );
