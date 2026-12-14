UPDATE
  NumGarePerMedia
  INNER JOIN ClassificaStagionale ON NumGarePerMedia.CodSocietà = ClassificaStagionale.Codsocietà
SET
  ClassificaStagionale.NumGare = [NumGarePerMedia]![GareDisputate];
