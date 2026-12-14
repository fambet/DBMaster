INSERT INTO RisultatiPerfomanceSottolimite (
  CodSocietà, Società, PuntiTab, OrdinePunteggio
)
SELECT
  RisultatiSocietaAppoggio.CodSocietà,
  RisultatiSocietaAppoggio.Società,
  Min(
    RisultatiSocietaAppoggio.PuntiTab
  ) AS MinDiPuntiTab,
  Max(
    RisultatiSocietaAppoggio.OrdinePunteggio
  ) AS OrdinePunteggio
FROM
  RisultatiSocietaAppoggio
GROUP BY
  RisultatiSocietaAppoggio.CodSocietà,
  RisultatiSocietaAppoggio.Società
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
