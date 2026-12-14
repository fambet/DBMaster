UPDATE
  NumGarePerMediaP2
  INNER JOIN ClassificaSocietà ON (
    NumGarePerMediaP2.CodSocietà = ClassificaSocietà.CodSocietà
  )
  AND (
    NumGarePerMediaP2.IdLocalità = ClassificaSocietà.IdLocalità
  )
SET
  ClassificaSocietà.NumGareP2 = [NumGarePerMediaP2]![GareDisputate];
