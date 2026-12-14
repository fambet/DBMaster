SELECT
  QryRisultati.DataI,
  Format([Località], ">") AS LocalitàTxt,
  QryRisultati.GaraNum,
  QryRisultati.Categoria,
  [DescCategoria] AS CategoriaTxt,
  Distanze.Gara,
  QryRisultati.Piazzamento,
  Format([Atleta], ">") AS AtletaTxt,
  Right([AnnoNascita], 2) AS AnnoNascitaTxt,
  Format([Sesso], ">") AS SessoTxt,
  Format(
    Mid([Società], 1, 25),
    ">"
  ) AS NomeSocietà,
  Format([MinG], "00")& "'" & Format([SecG], "00")& """" & Format([CentG], "00")& " " AS TempoGaraTxt,
  QryRisultati.Punteggio
FROM
  Distanze
  INNER JOIN QryRisultati ON Distanze.IdGara = QryRisultati.IdGara
WHERE
  (
    (
      (QryRisultati.EsitoGara) = 1
    )
    AND (
      (QryRisultati.IdLocalità) = [Forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
    AND (
      (QryRisultati.Livello) <> "f"
    )
  )
ORDER BY
  QryRisultati.GaraNum,
  QryRisultati.Categoria,
  QryRisultati.Piazzamento;
