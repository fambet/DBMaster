INSERT INTO NumGarePerMedia (
  IdLocalità, CodSocietà, GareDisputate
)
SELECT
  Max(
    RisultatiSocietaAppoggio.IdLocalità
  ) AS MaxDiIdLocalità,
  RisultatiSocietaAppoggio.CodSocietà,
  Count(
    RisultatiSocietaAppoggio.PuntiTab
  ) AS GareDisputate
FROM
  RisultatiSocietaAppoggio
WHERE
  (
    (
      (
        RisultatiSocietaAppoggio.PuntiTab
      ) > 0
    )
  )
GROUP BY
  RisultatiSocietaAppoggio.CodSocietà;
