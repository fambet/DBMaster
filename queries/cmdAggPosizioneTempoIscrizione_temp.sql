SELECT
  MeetingIscrizioni.PosizioneTempoIscrizione
FROM
  (
    MeetingIscrizioni
    INNER JOIN ParametriSerie ON MeetingIscrizioni.IdGaraLocalità = ParametriSerie.IdgaraLocalità
  )
  INNER JOIN Distanze ON MeetingIscrizioni.IdGara = Distanze.IdGara;
