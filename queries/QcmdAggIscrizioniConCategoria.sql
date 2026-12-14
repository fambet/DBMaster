UPDATE
  MeetingIscrizioni
  INNER JOIN QryImpIscrizioniConCategoria ON (
    MeetingIscrizioni.IdGaraLocalità = QryImpIscrizioniConCategoria.IdGaraLocalità
  )
  AND (
    MeetingIscrizioni.CodiceAtleta = QryImpIscrizioniConCategoria.CodiceAtleta
  )
SET
  MeetingIscrizioni.Min = [QryImpIscrizioniConCategoria]![Min],
  MeetingIscrizioni.Sec = [QryImpIscrizioniConCategoria]![Sec],
  MeetingIscrizioni.Cent = [QryImpIscrizioniConCategoria]![Cent],
  MeetingIscrizioni.TempoIscrizione = [QryImpIscrizioniConCategoria]![TempoIscrizione],
  MeetingIscrizioni.NumeroCartellino = [QryImpIscrizioniConCategoria]![NumeroCartellino];
