UPDATE
  NumGarePerMedia
  INNER JOIN ClassificaSocietà ON (
    NumGarePerMedia.IdLocalità = ClassificaSocietà.IdLocalità
  )
  AND (
    NumGarePerMedia.CodSocietà = ClassificaSocietà.CodSocietà
  )
SET
  ClassificaSocietà.NumGare = [ClassificaSocietà]![NumGare] + [NumGarePerMedia]![GareDisputate];
