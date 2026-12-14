UPDATE
  ClassificaStagionale
  INNER JOIN NumProveStagionale ON ClassificaStagionale.Codsocietà = NumProveStagionale.CodSocietà
SET
  ClassificaStagionale.NumProve = NumProveStagionale!NumProve;
