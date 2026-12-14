UPDATE
  QryImpIscrizioni
  INNER JOIN MeetingIscrizioni ON (
    QryImpIscrizioni.CodiceAtleta = MeetingIscrizioni.CodiceAtleta
  )
  AND (
    QryImpIscrizioni.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
  )
SET
  MeetingIscrizioni.Min = [QryImpIscrizioni]![Min],
  MeetingIscrizioni.Sec = [QryImpIscrizioni]![Sec],
  MeetingIscrizioni.Cent = [QryImpIscrizioni]![Cent],
  MeetingIscrizioni.TempoIscrizione = [QryImpIscrizioni]![TempoIscrizione],
  MeetingIscrizioni.NumeroCartellino = [QryImpIscrizioni]![NumeroCartellino];
