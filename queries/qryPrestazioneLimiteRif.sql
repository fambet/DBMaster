SELECT DISTINCT TOP 1
  RisultatiSocietaAppoggio.PuntiTab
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
ORDER BY
  RisultatiSocietaAppoggio.PuntiTab;
