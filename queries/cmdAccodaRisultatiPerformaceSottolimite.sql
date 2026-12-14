INSERT INTO RisultatiPerfomanceSottolimite (
  IdLocalità, CodSocietà, Società, PuntiTab,
  OrdinePunteggio
)
SELECT
  RisultatiSocietaAppoggio.IdLocalità,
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
  RisultatiSocietaAppoggio.IdLocalità,
  RisultatiSocietaAppoggio.CodSocietà,
  RisultatiSocietaAppoggio.Società
HAVING
  (
    (
      (
        RisultatiSocietaAppoggio.IdLocalità
      ) = [forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
    AND (
      (
        Max(
          RisultatiSocietaAppoggio.OrdinePunteggio
        )
      ) < [forms]![LocalitàDati]![LimitePerformance]
    )
  );
