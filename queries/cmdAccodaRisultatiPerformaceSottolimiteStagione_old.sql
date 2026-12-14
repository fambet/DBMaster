INSERT INTO RisultatiPerfomanceSottolimite (
  IdLocalità, CodSocietà, Società, Punteggio,
  PuntiTab, OrdinePunteggio
)
SELECT
  RisultatiSocietaAppoggio.IdLocalità,
  RisultatiSocietaAppoggio.CodSocietà,
  RisultatiSocietaAppoggio.Società,
  RisultatiSocietaAppoggio.Punteggio,
  Min(
    RisultatiSocietaAppoggio.PuntiTab
  ) AS MinDiPuntiTab,
  Max(
    RisultatiSocietaAppoggio.OrdinePunteggio
  ) AS OrdinePunteggio
FROM
  RisultatiSocietaAppoggio
GROUP BY
  RisultatiSocietaAppoggio.IdLocalità,
  RisultatiSocietaAppoggio.CodSocietà,
  RisultatiSocietaAppoggio.Società,
  RisultatiSocietaAppoggio.Punteggio
HAVING
  (
    (
      (
        Max(
          RisultatiSocietaAppoggio.OrdinePunteggio
        )
      ) < 20
    )
  );
