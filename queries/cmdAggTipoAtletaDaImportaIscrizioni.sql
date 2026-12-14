UPDATE
  ImportaIscrizioni
  INNER JOIN MeetingAtleti ON (
    ImportaIscrizioni.Atleta = MeetingAtleti.Atleta
  )
  AND (
    ImportaIscrizioni.Anno = MeetingAtleti.AnnoNascita
  )
  AND (
    ImportaIscrizioni.Sesso = MeetingAtleti.Sesso
  )
  AND (
    ImportaIscrizioni.CodSocietà = MeetingAtleti.CodSocietà
  )
SET
  MeetingAtleti.TipoAtleta = [ImportaIscrizioni]![TipoAtleta];
