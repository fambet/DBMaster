SELECT
  IIf(
    [QryRisultati]![CodiceAtleta] Like "*x*",
    "???000000", [QryRisultati]![CodiceAtleta]
  ) AS CodiceAtleta,
  Format([Atleta], ">") AS AtletaTxt,
  QryRisultati.AnnoNascita,
  Format([Sesso], ">") AS SessoTxt,
  Mid([DescCategoria], 1, 1)& Mid([DescCategoria], 3, 2) AS Categ,
  IIf(
    [QryRisultati]![CodSocietà] Like "*X*",
    "???000000", [QryRisultati]![CodSocietà]
  ) AS CodSocietà,
  Format([Società], ">") AS NomeSocietà,
  QryRisultati.IdGara,
  Format([MinG], "00")& "'" & Format([SecG], "00")& """" & Format([CentG], "00") AS TempoGaraTxt,
  QryRisultati.IdVasca,
  QryRisultati.PunteggioTxt,
  QryRisultati.PuntiTab,
  QryRisultati.PuntiTabTxt,
  Format([Min], "00")& "'" & Format([Sec], "00")& """" & Format([Cent], "00") AS TempoIscrizioneTxt,
  QryRisultati.EsitoGara,
  QryRisultati.FuoriGara
FROM
  QryRisultati
WHERE
  (
    (
      (QryRisultati.IdGara) Not Like "aus*"
    )
    AND (
      (QryRisultati.IdVasca) = [vascaImp]
    )
    AND (
      (QryRisultati.Categoria) Is Not Null
    )
    AND (
      (QryRisultati.TipoCrono) = [CronoImp]
    )
    AND (
      (QryRisultati.CodSocietà) Not Like "x*"
    )
    AND (
      (QryRisultati.Livello) <> "f"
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
