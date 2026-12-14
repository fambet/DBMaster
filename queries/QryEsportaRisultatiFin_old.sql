SELECT
  IIf(
    [QryRisultati]![CodiceAtleta] Like "*x*",
    "???000000", [QryRisultati]![CodiceAtleta]
  ) AS CodiceAtleta,
  Format(
    Mid([Atleta], 1, 25),
    ">"
  ) AS AtletaTxt,
  QryRisultati.AnnoNascita,
  Format([Sesso], ">") AS SessoTxt,
  Mid([DescCategoria], 1, 1)& Mid([DescCategoria], 3, 2) AS Categ,
  IIf(
    [QryRisultati]![CodSocietà] Like "*X*",
    "???000000", [QryRisultati]![CodSocietà]
  ) AS CodSocietà,
  Format(
    Mid([Società], 1, 18),
    ">"
  ) AS NomeSocietà,
  QryRisultati.IdGara,
  Format([MinG], "00")& "." & Format([SecG], "00")& "." & Format([CentG], "00") AS TempoGaraTxt,
  QryRisultati.IdVasca,
  QryRisultati.PunteggioTxt,
  QryRisultati.PuntiTabTxt
FROM
  QryRisultati
WHERE
  (
    (
      (QryRisultati.IdGara) Not Like "aus*"
    )
    AND (
      (QryRisultati.Categoria) Is Not Null
    )
    AND (
      (QryRisultati.EsitoGara) = 1
    )
    AND (
      (QryRisultati.FuoriGara) = False
    )
  )
ORDER BY
  Format([Sesso], ">"),
  QryRisultati.Turno,
  QryRisultati.GaraNum,
  QryRisultati.Sesso,
  QryRisultati.Categoria,
  QryRisultati.Piazzamento;
