INSERT INTO ClassificaStagionaleFiltro (
  TipoCampionato, CodSocietà, IdLocalità,
  Punteggio, PunteggioGare, Oro, Argento,
  Bronzo
)
SELECT
  QryClassificaStagionale.TipoCampionato,
  QryClassificaStagionale.CodSocietà,
  QryClassificaStagionale.IdLocalità,
  Sum(
    [QryClassificaStagionale]![Punteggio]
  ) AS Punteggio,
  Sum(
    [QryClassificaStagionale]![PunteggioGare]
  ) AS PunteggioGare,
  Sum(QryClassificaStagionale.Oro) AS SommaDiOro,
  Sum(
    QryClassificaStagionale.Argento
  ) AS SommaDiArgento,
  Sum(QryClassificaStagionale.Bronzo) AS SommaDiBronzo
FROM
  QryClassificaStagionale
  LEFT JOIN ClStagionaleSocietàSel ON (
    QryClassificaStagionale.CodSocietà = ClStagionaleSocietàSel.CodSocietà
  )
  AND (
    QryClassificaStagionale.IdLocalità = ClStagionaleSocietàSel.IdLocalità
  )
WHERE
  (
    (
      (
        QryClassificaStagionale.TipoCampionato
      ) = [CampionatoImp]
    )
  )
GROUP BY
  QryClassificaStagionale.TipoCampionato,
  QryClassificaStagionale.CodSocietà,
  QryClassificaStagionale.IdLocalità,
  QryClassificaStagionale.DataManifestazione,
  ClStagionaleSocietàSel.IdLocalità,
  ClStagionaleSocietàSel.CodSocietà
HAVING
  (
    (
      (
        Sum(
          [QryClassificaStagionale]![Punteggio]
        )
      ) > 0
    )
    AND (
      (
        ClStagionaleSocietàSel.IdLocalità
      ) Is Null
    )
    AND (
      (
        ClStagionaleSocietàSel.CodSocietà
      ) Is Null
    )
  )
ORDER BY
  Sum(
    [QryClassificaStagionale]![Punteggio]
  ),
  QryClassificaStagionale.DataManifestazione;
