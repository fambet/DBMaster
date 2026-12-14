INSERT INTO ClassificaSocietà (
  IdLocalità, CodSocietà, Punteggio,
  Oro, Argento, Bronzo, NumGare, TipoAtleti
)
SELECT
  PuntiBaseSocietà.IdLocalità,
  PuntiBaseSocietà.CodiceSocietà,
  PuntiBaseSocietà.PuntiBase,
  PuntiBaseSocietà.Oro,
  PuntiBaseSocietà.Arg,
  PuntiBaseSocietà.Bro,
  PuntiBaseSocietà.NumRisultati,
  PuntiBaseSocietà.TipoAtleti
FROM
  PuntiBaseSocietà
  LEFT JOIN ClassificaSocietà ON (
    PuntiBaseSocietà.[IdLocalità] = ClassificaSocietà.[IdLocalità]
  )
  AND (
    PuntiBaseSocietà.[CodiceSocietà] = ClassificaSocietà.[CodSocietà]
  )
  AND (
    PuntiBaseSocietà.TipoAtleti = ClassificaSocietà.TipoAtleti
  )
WHERE
  (
    (
      (ClassificaSocietà.CodSocietà) Is Null
    )
    AND (
      (ClassificaSocietà.IdLocalità) Is Null
    )
    AND (
      (ClassificaSocietà.TipoAtleti) Is Null
    )
  );
