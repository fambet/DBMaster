INSERT INTO ClassificaStagionale (
  DescCampionato, IdFascia, DescFascia,
  Codsocietà, Società, Punteggio, PunteggioGare,
  NumAtleti, Oro, Argento, Bronzo, ProveBonus,
  MaggiorazionePercentoBonus
)
SELECT
  TipoCampionato.DescCampionato,
  Fasce.IdFascia,
  Fasce.DescFascia,
  QryClassificaStagionale.CodSocietà,
  Società.Società,
  Sum(
    [QryClassificaStagionale]![Punteggio]
  ) AS Punteggio,
  Sum(
    [QryClassificaStagionale]![PunteggioGare]
  ) AS PunteggioGare,
  AtletiSocietàCoppaToscana.Atleti,
  Sum(QryClassificaStagionale.Oro) AS SommaDiOro,
  Sum(
    QryClassificaStagionale.Argento
  ) AS SommaDiArgento,
  Sum(QryClassificaStagionale.Bronzo) AS SommaDiBronzo,
  [Forms]![ClassificaStagionale]![ProveBonus] AS ProveBonus,
  [Forms]![ClassificaStagionale]![MaggiorazioneBonus] AS MaggiorazioneBonus
FROM
  (
    (
      Società
      INNER JOIN AtletiSocietàCoppaToscana ON Società.CodSocietà = AtletiSocietàCoppaToscana.CodSocietà
    )
    LEFT JOIN Fasce ON Società.IdFascia = Fasce.IdFascia
  )
  INNER JOIN (
    TipoCampionato
    INNER JOIN QryClassificaStagionale ON TipoCampionato.TipoCampionato = QryClassificaStagionale.TipoCampionato
  ) ON Società.CodSocietà = QryClassificaStagionale.CodSocietà
WHERE
  (
    (
      (TipoCampionato.TipoCampionato) = [CampionatoImp]
    )
  )
GROUP BY
  TipoCampionato.DescCampionato,
  Fasce.IdFascia,
  Fasce.DescFascia,
  QryClassificaStagionale.CodSocietà,
  Società.Società,
  AtletiSocietàCoppaToscana.Atleti
ORDER BY
  Fasce.IdFascia,
  Sum(
    [QryClassificaStagionale]![Punteggio]
  ) DESC,
  Sum(
    [QryClassificaStagionale]![PunteggioGare]
  ) DESC,
  AtletiSocietàCoppaToscana.Atleti,
  Sum(QryClassificaStagionale.Oro) DESC,
  Sum(
    QryClassificaStagionale.Argento
  ) DESC,
  Sum(QryClassificaStagionale.Bronzo) DESC;
