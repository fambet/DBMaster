INSERT INTO NumGarePerMedia (
  IdLocalità, CodSocietà, GareDisputate
)
SELECT
  RisultatiSocietaAppoggio.IdLocalità,
  RisultatiSocietaAppoggio.CodSocietà,
  Count(
    RisultatiSocietaAppoggio.Punteggio
  ) AS GareDisputate
FROM
  RisultatiSocietaAppoggio
WHERE
  (
    (
      (
        RisultatiSocietaAppoggio.Punteggio
      ) > 0
    )
    AND (
      (RisultatiSocietaAppoggio.Turno) <= [TurnoImp]
    )
    AND (
      (
        RisultatiSocietaAppoggio.TipoAtleti
      ) = "M"
    )
  )
GROUP BY
  RisultatiSocietaAppoggio.IdLocalità,
  RisultatiSocietaAppoggio.CodSocietà
HAVING
  (
    (
      (
        RisultatiSocietaAppoggio.IdLocalità
      ) = [LocalitaImp]
    )
  );
