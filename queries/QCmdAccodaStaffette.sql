INSERT INTO Staffette (
  IdGaraLocalità, CodSocietà, CategoriaStaffetta,
  Sesso, Stagione, Min, Sec, Cent, Registrazione,
  TempoStaffetta, MinG, SecG, CentG,
  CodiceAtleta1, CodiceAtleta2, CodiceAtleta3,
  CodiceAtleta4, MinG1, MinG2, MinG3,
  MinG4, SecG1, SecG2, SecG3, SecG4,
  CentG1, CentG2, CentG3, CentG4, EsitoGara,
  Piazzamento, Passaggio1, Passaggio2,
  Passaggio3, Punteggio, Valida
)
SELECT
  [GareLocalità].[IdGaraLocalità],
  [IscRisStafXls].[CodSocietà],
  [IscRisStafXls].[CategoriaStaffetta],
  [IscRisStafXls].[Sesso],
  [IscRisStafXls].[Stagione],
  [IscRisStafXls].[Min],
  [IscRisStafXls].[Sec],
  [IscRisStafXls].[Cent],
  [IscRisStafXls].[Registrazione],
  [IscRisStafXls].[TempoStaffetta],
  [IscRisStafXls].[MinG],
  [IscRisStafXls].[SecG],
  [IscRisStafXls].[CentG],
  [IscRisStafXls].[CodiceAtleta1],
  [IscRisStafXls].[CodiceAtleta2],
  [IscRisStafXls].[CodiceAtleta3],
  [IscRisStafXls].[CodiceAtleta4],
  [IscRisStafXls].[MinG1],
  [IscRisStafXls].[MinG2],
  [IscRisStafXls].[MinG3],
  [IscRisStafXls].[MinG4],
  [IscRisStafXls].[SecG1],
  [IscRisStafXls].[SecG2],
  [IscRisStafXls].[SecG3],
  [IscRisStafXls].[SecG4],
  [IscRisStafXls].[CentG1],
  [IscRisStafXls].[CentG2],
  [IscRisStafXls].[CentG3],
  [IscRisStafXls].[CentG4],
  [IscRisStafXls].[EsitoGara],
  [IscRisStafXls].[Piazzamento],
  [IscRisStafXls].[Passaggio1],
  [IscRisStafXls].[Passaggio2],
  [IscRisStafXls].[Passaggio3],
  [IscRisStafXls].[Punteggio],
  [IscRisStafXls].[Valida]
FROM
  Distanze
  INNER JOIN (
    IscRisStafXls
    INNER JOIN GareLocalità ON (
      [IscRisStafXls].[IdGara] = [GareLocalità].[IdGara]
    )
    AND (
      [IscRisStafXls].[Sesso] = [GareLocalità].[Sesso]
    )
  ) ON [Distanze].[IdGara] = [GareLocalità].[IdGara]
WHERE
  (
    (
      ([IscRisStafXls].[EsitoGara]) <> "2"
    )
    And (
      ([Distanze].[Staffetta]) = Yes
    )
    And (
      ([GareLocalità].[IdLocalità]) = [Forms]![ImpostaLocalitàmeeting]![CercaLocalità]
    )
  );
