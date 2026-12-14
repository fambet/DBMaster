INSERT INTO ClStagionaleSocietàSel (
  TipoCampionato, CodSocietà, IdLocalità,
  Punteggio, PunteggioGare, Oro, Argento,
  Bronzo
)
SELECT
  ClassificaStagionaleFiltro.TipoCampionato,
  ClassificaStagionaleFiltro.CodSocietà,
  ClassificaStagionaleFiltro.IdLocalità,
  ClassificaStagionaleFiltro.Punteggio,
  ClassificaStagionaleFiltro.PunteggioGare,
  ClassificaStagionaleFiltro.Oro,
  ClassificaStagionaleFiltro.Argento,
  ClassificaStagionaleFiltro.Bronzo
FROM
  (
    ClassificaStagionaleFiltro
    INNER JOIN Società ON ClassificaStagionaleFiltro.CodSocietà = Società.CodSocietà
  )
  INNER JOIN Località ON ClassificaStagionaleFiltro.IdLocalità = Località.IdLocalità
WHERE
  (
    (
      (Società.CodRegSocietà) = IIf(
        [Località]![TipoCampionato] <> 1,
        [Società]![CodRegSocietà],
        IIf(
          DLookUp("Regione", "ParametriLoc") = "ITA",
          [Società]![CodRegSocietà],
          DLookUp("Regione", "ParametriLoc")
        )
      )
    )
  )
GROUP BY
  ClassificaStagionaleFiltro.TipoCampionato,
  ClassificaStagionaleFiltro.CodSocietà,
  ClassificaStagionaleFiltro.IdLocalità,
  ClassificaStagionaleFiltro.Punteggio,
  ClassificaStagionaleFiltro.PunteggioGare,
  ClassificaStagionaleFiltro.Oro,
  ClassificaStagionaleFiltro.Argento,
  ClassificaStagionaleFiltro.Bronzo;
