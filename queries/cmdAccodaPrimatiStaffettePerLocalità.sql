INSERT INTO PrimatiPerLocalita (
  CodiceAtleta, Atleta, IdVasca, Categoria,
  SessoGara, Sesso, Società, IdGara,
  OreG1, MinG1, SecG1, CentG1, TempoGaraTxt,
  IdLocalità, DescLocalità, IdPrimato,
  DescPrimatoTxt, TempoPrec, OrePrec,
  MinPrec, SecPrec, CentPrec
)
SELECT
  Staffette.CodSocietà,
  [Atleta1txt] + " - " + [Atleta2txt] + " - " + [atleta3txt] + " - " + [atleta4txt] AS Atleta,
  GareLocalità.IdVasca,
  [DescCategorie]![Categoria] AS Categoria,
  GareLocalità.Sesso AS SessoGara,
  IIf(
    [Staffette]![Sesso] = "z", "X", [Staffette]![Sesso]
  ) AS Sesso,
  Società.Società,
  [GareLocalità]![IdGara] AS IdGara,
  Format(
    Int([TempoStaffetta] / 3600),
    "0"
  ) AS OreG1,
  Format(
    Int(
      ([tempoStaffetta] - [oreg1] * 3600) / 60
    ),
    "00"
  ) AS MinG1,
  Format(
    Int(
      [TempoStaffetta] - [oreg1] * 3600 - [ming1] * 60
    ),
    "00"
  ) AS SecG1,
  Format(
    (
      [TempoStaffetta] - Int([TempoStaffetta])
    ) * 100,
    "00"
  ) AS CentG1,
  IIf(
    [TempoStaffetta] > 0,
    Format([MinG], "00\.")& Format([SecG], "00\.")& Format([CentG], "00"),
    ""
  ) AS TempoGaraTxt,
  Località.IdLocalità,
  Località.Descrizione AS DescLocalità,
  TipoPrimati.IdPrimato,
  [DescPrimato] & " (" & [DescCategorie]![DescCategoria] & ")" AS DescPrimatoTxt,
  IIf(
    [Staffette]![IdRecord] > 0,
    IIf(
      [PrimatoPrec] >= 3600, [OrePrec] & " " & [MinPrec] & " " & [SecPrec] & " " & [CentPrec],
      [MinPrec] & " " & [SecPrec] & " " & [CentPrec]
    ),
    ""
  ) AS TempoPrec,
  IIf(
    [Staffette]![IdRecord] > 0,
    Format(
      Int([PrimatoPrec] / 3600),
      "0"
    ),
    0
  ) AS OrePrec,
  IIf(
    [Staffette]![IdRecord] > 0,
    Format(
      Int(
        ([PrimatoPrec] - [orePrec] * 3600) / 60
      ),
      "00"
    ),
    0
  ) AS MinPrec,
  IIf(
    [Staffette]![IdRecord] > 0,
    Format(
      Int(
        [PrimatoPrec] - [orePrec] * 3600 - [minPrec] * 60
      ),
      "00"
    ),
    0
  ) AS SecPrec,
  IIf(
    [Staffette]![IdRecord] > 0,
    Format(
      (
        [PrimatoPrec] - Int([PrimatoPrec])
      ) * 100,
      "00"
    ),
    0
  ) AS CentPrec
FROM
  Società
  INNER JOIN (
    DescCategorie
    INNER JOIN (
      Distanze
      INNER JOIN (
        (
          Località
          INNER JOIN GareLocalità ON Località.IdLocalità = GareLocalità.IdLocalità
        )
        INNER JOIN (
          (
            Staffette
            INNER JOIN MeetingStaffette_rido ON (
              Staffette.IdGaraLocalità = MeetingStaffette_rido.IdGaraLocalità
            )
            AND (
              Staffette.Registrazione = MeetingStaffette_rido.Registrazione
            )
          )
          INNER JOIN TipoPrimati ON Staffette.Primato = TipoPrimati.IdPrimato
        ) ON GareLocalità.IdGaraLocalità = Staffette.IdGaraLocalità
      ) ON Distanze.IdGara = GareLocalità.IdGara
    ) ON DescCategorie.Categoria = Staffette.CategoriaStaffetta
  ) ON Società.CodSocietà = Staffette.CodSocietà
WHERE
  (
    (
      (Località.IdLocalità) = [Forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
    AND (
      (TipoPrimati.IdPrimato) > 0
      And (TipoPrimati.IdPrimato) < 10
    )
    AND (
      (Staffette.Piazzamento) = 1
    )
  );
