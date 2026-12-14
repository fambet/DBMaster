SELECT
  QryEsportaRisultati.*,
  [QryEsportaRisultati]![PunteggioTxt] AS PunteggioTxt2,
  GareLocalità.GaraNum,
  IIf(
    [GaraValida], [Piazzamento], "fc"
  ) AS Piazzamentotxt
FROM
  (
    (
      QryEsportaRisultati
      INNER JOIN DescCategorie ON QryEsportaRisultati.Categoria = DescCategorie.Categoria
    )
    INNER JOIN GareLocalità ON QryEsportaRisultati.IdGaraLocalità = GareLocalità.IdGaraLocalità
  )
  INNER JOIN Località ON GareLocalità.IdLocalità = Località.IdLocalità
WHERE
  (
    (
      (QryEsportaRisultati.Regione) = IIf(
        [Località]![TipoCampionato] <> 1,
        [Società]![Regione],
        DLookUp("regione", "parametriloc")
      )
    )
    AND (
      (GareLocalità.Livello) <> "f"
    )
  )
ORDER BY
  GareLocalità.Turno,
  GareLocalità.GaraNum,
  QryEsportaRisultati.SessoTxt,
  IIf(
    [IdGara] Like "aus*", [Piazzamento],
    [DescCategorie]![Ordinamento]
  ),
  QryEsportaRisultati.EsitoGara,
  QryEsportaRisultati.TempoGara;
