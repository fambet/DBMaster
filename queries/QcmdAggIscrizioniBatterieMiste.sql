UPDATE
  QryImpIscrizioniBatterieMiste
  INNER JOIN MeetingIscrizioni ON (
    QryImpIscrizioniBatterieMiste.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
  )
  AND (
    QryImpIscrizioniBatterieMiste.CodiceAtleta = MeetingIscrizioni.CodiceAtleta
  )
SET
  MeetingIscrizioni.Min = [QryImpIscrizioniBatterieMiste]![Min],
  MeetingIscrizioni.Sec = [QryImpIscrizioniBatterieMiste]![Sec],
  MeetingIscrizioni.Cent = [QryImpIscrizioniBatterieMiste]![Cent],
  MeetingIscrizioni.TempoIscrizione = [QryImpIscrizioniBatterieMiste]![TempoIscrizione],
  MeetingIscrizioni.NumeroCartellino = [QryImpIscrizioniBatterieMiste]![NumeroCartellino];
