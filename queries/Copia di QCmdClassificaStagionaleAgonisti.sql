INSERT INTO ClassificaStagionale (
  DescCampionato, CodSocietà, Società,
  Punteggio, PunteggioGare, Oro, Argento,
  Bronzo, ProveBonus, MaggiorazionePercentoBonus
)
SELECT
  TipoCampionato.DescCampionato,
  QryClassificaStagionaleAgonisti.CodSocietà,
  Società.Società,
  Sum(
    [QryClassificaStagionaleAgonisti]![Punteggio]
  ) AS Punteggio,
  Sum(
    [QryClassificaStagionaleAgonisti]![PunteggioGare]
  ) AS PunteggioGare,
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
    QryClassificaStagionaleAgonisti
    INNER JOIN TipoCampionato ON QryClassificaStagionaleAgonisti.TipoCampionato = TipoCampionato.TipoCampionato
  )
  INNER JOIN Società ON QryClassificaStagionaleAgonisti.CodSocietà = Società.CodSocietà
WHERE
  (
    (
      (
        QryClassificaStagionaleAgonisti.TipoCampionato
      ) = [CampionatoImp]
    )
  )
GROUP BY
  TipoCampionato.DescCampionato,
  QryClassificaStagionaleAgonisti.CodSocietà,
  Società.Società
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
