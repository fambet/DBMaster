SELECT
  MeetingStaffette.Turno,
  MeetingStaffette.Registrazione AS Reg,
  MeetingStaffette.DescStaffetta,
  MeetingStaffette.Sesso,
  MeetingStaffette.Società,
  IIf(
    [TipoAtleta] = "M",
    AggCatStaffettaMaster([LimiteInf]),
    AggCatStaffettaAgonisti(
      [categoria1], [categoria2], [categoria3],
      [categoria4]
    )
  ) AS CatCalc,
  MeetingStaffette.CategoriaStaffetta AS CatStaff,
  MeetingStaffette.Categoria1 AS Cat1,
  MeetingStaffette.Categoria2 AS Cat2,
  MeetingStaffette.Categoria3 AS Cat3,
  MeetingStaffette.Categoria4 AS Cat4,
  MeetingStaffette.TempoGaraTxt
FROM
  MeetingStaffette
WHERE
  (
    (
      (
        IIf(
          [TipoAtleta] = "M",
          AggCatStaffettaMaster([LimiteInf]),
          AggCatStaffettaAgonisti(
            [categoria1], [categoria2], [categoria3],
            [categoria4]
          )
        )
      ) <> [categoriaStaffetta]
    )
    AND (
      (MeetingStaffette.CodiceAtleta1) <> "000000"
    )
    AND (
      (MeetingStaffette.CodiceAtleta2) <> "000000"
    )
    AND (
      (MeetingStaffette.CodiceAtleta3) <> "000000"
    )
    AND (
      (MeetingStaffette.CodiceAtleta4) <> "000000"
    )
    AND (
      (MeetingStaffette.Valida) = True
    )
    AND (
      (MeetingStaffette.EsitoGara) = 1
      Or (MeetingStaffette.EsitoGara) = 2
    )
  )
ORDER BY
  MeetingStaffette.Turno;
