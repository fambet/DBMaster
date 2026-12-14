UPDATE
  QryImpIscrizioniBatterieMisteConCategoria
  INNER JOIN MeetingIscrizioni ON (
    QryImpIscrizioniBatterieMisteConCategoria.CodiceAtleta = MeetingIscrizioni.CodiceAtleta
  )
  AND (
    QryImpIscrizioniBatterieMisteConCategoria.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
  )
SET
  MeetingIscrizioni.Min = [QryImpIscrizioniBatterieMisteConCategoria]![Min],
  MeetingIscrizioni.Sec = [QryImpIscrizioniBatterieMisteConCategoria]![Sec],
  MeetingIscrizioni.Cent = [QryImpIscrizioniBatterieMisteConCategoria]![Cent],
  MeetingIscrizioni.TempoIscrizione = [QryImpIscrizioniBatterieMisteConCategoria]![TempoIscrizione],
  MeetingIscrizioni.NumeroCartellino = [QryImpIscrizioniBatterieMisteConCategoria]![NumeroCartellino];
