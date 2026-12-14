INSERT INTO ClassificaStagionale (
  DescCampionato, IdFascia, DescFascia,
  Codsocietà, Società, Punteggio, PunteggioGare,
  NumAtleti, Oro, Argento, Bronzo
)
SELECT
  TipoCampionato.DescCampionato,
  FasceUisp.IdFascia,
  FasceUisp.DescFascia,
  ClStagionaleSocietàSel.CodSocietà,
  Società.Società,
  Sum(
    [ClStagionaleSocietàSel]![Punteggio]
  ) AS Punteggio,
  Sum(
    [ClStagionaleSocietàSel]![PunteggioGare]
  ) AS PunteggioGare,
  AtletiSocietàCoppaToscana.Atleti,
  Sum(ClStagionaleSocietàSel.Oro) AS SommaDiOro,
  Sum(ClStagionaleSocietàSel.Argento) AS SommaDiArgento,
  Sum(ClStagionaleSocietàSel.Bronzo) AS SommaDiBronzo
FROM
  (
    (
      (
        ClStagionaleSocietàSel
        INNER JOIN TipoCampionato ON ClStagionaleSocietàSel.TipoCampionato = TipoCampionato.TipoCampionato
      )
      INNER JOIN Società ON ClStagionaleSocietàSel.CodSocietà = Società.CodSocietà
    )
    INNER JOIN AtletiSocietàCoppaToscana ON Società.CodSocietà = AtletiSocietàCoppaToscana.CodSocietà
  )
  INNER JOIN FasceUisp ON Società.IdFascia = FasceUisp.IdFascia
GROUP BY
  TipoCampionato.DescCampionato,
  FasceUisp.IdFascia,
  FasceUisp.DescFascia,
  ClStagionaleSocietàSel.CodSocietà,
  Società.Società,
  AtletiSocietàCoppaToscana.Atleti
ORDER BY
  FasceUisp.IdFascia,
  Sum(
    [ClStagionaleSocietàSel]![Punteggio]
  ) DESC,
  Sum(
    [ClStagionaleSocietàSel]![PunteggioGare]
  ) DESC,
  AtletiSocietàCoppaToscana.Atleti,
  Sum(ClStagionaleSocietàSel.Oro) DESC,
  Sum(ClStagionaleSocietàSel.Argento) DESC,
  Sum(ClStagionaleSocietàSel.Bronzo) DESC;
