INSERT INTO ClassificaStagionale (
  DescCampionato, CodSocietà, Società,
  Punteggio, PunteggioGare, NumAtleti,
  Oro, Argento, Bronzo, ProveBonus,
  MaggiorazionePercentoBonus
)
SELECT
  TipoCampionato.Desccampionatoagonisti AS DescCampionato,
  QryClassificaStagionaleAgonisti.CodSocietà,
  Società.Società,
  Sum(
    [QryClassificaStagionaleAgonisti]![Punteggio]
  ) AS Punteggio,
  Sum(
    [QryClassificaStagionaleAgonisti]![PunteggioGare]
  ) AS PunteggioGare,
  AtletiSocietàCoppaToscanaAgonisti.Atleti,
  Sum(
    QryClassificaStagionaleAgonisti.Oro
  ) AS SommaDiOro,
  Sum(
    QryClassificaStagionaleAgonisti.Argento
  ) AS SommaDiArgento,
  Sum(
    QryClassificaStagionaleAgonisti.Bronzo
  ) AS SommaDiBronzo,
  [Forms]![ClassificaStagionale]![ProveBonus] AS ProveBonus,
  [Forms]![ClassificaStagionale]![MaggiorazioneBonus] AS MaggiorazioneBonus
FROM
  (
    (
      QryClassificaStagionaleAgonisti
      INNER JOIN TipoCampionato ON QryClassificaStagionaleAgonisti.TipoCampionato = TipoCampionato.TipoCampionato
    )
    INNER JOIN Società ON QryClassificaStagionaleAgonisti.CodSocietà = Società.CodSocietà
  )
  INNER JOIN AtletiSocietàCoppaToscanaAgonisti ON Società.CodSocietà = AtletiSocietàCoppaToscanaAgonisti.CodSocietà
WHERE
  (
    (
      (
        QryClassificaStagionaleAgonisti.TipoCampionato
      ) = [CampionatoImp]
    )
  )
GROUP BY
  TipoCampionato.Desccampionatoagonisti,
  QryClassificaStagionaleAgonisti.CodSocietà,
  Società.Società,
  AtletiSocietàCoppaToscanaAgonisti.Atleti
HAVING
  (
    (
      (
        Sum(
          [QryClassificaStagionaleAgonisti]![Punteggio]
        )
      ) > 0
    )
  )
ORDER BY
  Sum(
    [QryClassificaStagionaleAgonisti]![Punteggio]
  ) DESC,
  Sum(
    [QryClassificaStagionaleAgonisti]![PunteggioGare]
  ) DESC,
  Sum(
    QryClassificaStagionaleAgonisti.Oro
  ) DESC,
  Sum(
    QryClassificaStagionaleAgonisti.Argento
  ) DESC,
  Sum(
    QryClassificaStagionaleAgonisti.Bronzo
  ) DESC;
