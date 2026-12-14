SELECT
  MeetingStaffette.DataI,
  Format([Località], ">") AS LocalitàTxt,
  MeetingStaffette.GaraNum,
  DescCategorie.DescCategoria AS Categoria,
  DescCategorie.DescCategoria2 AS CategoriaTxt,
  MeetingStaffette.Gara,
  MeetingStaffette.Piazzamento,
  "" AS AtletaTxt,
  "" AS AnnoNascitaTxt,
  Format([Sesso], ">") AS SessoTxt,
  Format(
    Mid([Società], 1, 25),
    ">"
  ) AS NomeSocietà,
  Format([MinG], "00")& "'" & Format([SecG], "00")& """" & Format([CentG], "00")& " " AS TempoGaraTxt,
  MeetingStaffette.Punteggio
FROM
  MeetingStaffette
  INNER JOIN DescCategorie ON MeetingStaffette.CategoriaStaffetta = DescCategorie.Categoria
WHERE
  (
    (
      (MeetingStaffette.Piazzamento) <> 0
    )
  )
ORDER BY
  MeetingStaffette.GaraNum,
  MeetingStaffette.Piazzamento;
