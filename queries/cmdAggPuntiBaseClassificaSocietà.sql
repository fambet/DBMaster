UPDATE
  PuntiBaseSocietà
  INNER JOIN ClassificaSocietà ON (
    PuntiBaseSocietà.[IdLocalità] = ClassificaSocietà.[IdLocalità]
  )
  AND (
    PuntiBaseSocietà.[CodiceSocietà] = ClassificaSocietà.[CodSocietà]
  )
  AND (
    PuntiBaseSocietà.TipoAtleti = ClassificaSocietà.TipoAtleti
  )
SET
  ClassificaSocietà.Base = [PuntiBaseSocietà]![PuntiBase],
  ClassificaSocietà.Oro = [ClassificaSocietà]![Oro] + [PuntiBaseSocietà]![Oro],
  ClassificaSocietà.Argento = [ClassificaSocietà]![Argento] + [PuntiBaseSocietà]![Arg],
  ClassificaSocietà.Bronzo = [ClassificaSocietà]![Bronzo] + [PuntiBaseSocietà]![Bro],
  ClassificaSocietà.NumGare = [ClassificaSocietà]![NumGare] + [PuntiBaseSocietà]![NumRisultati];
