PARAMETERS [forms]![ImpostaLocalitàMeeting]![CercaLocalità] Long;
TRANSFORM
  CInt(
    nz(
      Count([Staffette]![CodSocietà]),
      0
    )
  ) AS Espr2
SELECT
  Località.IdLocalità,
  Società.Società AS Denominazione,
  Count([Staffette]![CodSocietà]) AS TotStaffette
FROM
  Società
  INNER JOIN (
    (
      Località
      INNER JOIN LocalitàTurni ON Località.IdLocalità = LocalitàTurni.IdLocalità
    )
    INNER JOIN (
      DescCategorie
      INNER JOIN (
        GareLocalità
        INNER JOIN Staffette ON GareLocalità.IdGaraLocalità = Staffette.IdGaraLocalità
      ) ON DescCategorie.Categoria = Staffette.CategoriaStaffetta
    ) ON (
      LocalitàTurni.Turno = GareLocalità.Turno
    )
    AND (
      LocalitàTurni.IdLocalità = GareLocalità.IdLocalità
    )
  ) ON Società.CodSocietà = Staffette.CodSocietà
WHERE
  (
    (
      (Località.IdLocalità) = [forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
  )
GROUP BY
  Località.IdLocalità,
  Società.Società
PIVOT
  IIf(
    [DescCategorie]![TipoAtleta] = "A",
    "Agonisti", "Master"
  ) In ("Agonisti", "Master");
