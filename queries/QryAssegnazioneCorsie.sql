SELECT
  GareLocalità.Turno,
  GareLocalità.GaraNum,
  MeetingIscrizioni.Batteria,
  MeetingIscrizioni.PosizioneTempoIscrizione,
  GareLocalità.IdGaraLocalità,
  MeetingIscrizioni.OrdinePartenza
FROM
  (
    GareLocalità
    INNER JOIN StampaProgramma ON GareLocalità.IdGaraLocalità = StampaProgramma.IdGaraLocalità
  )
  INNER JOIN MeetingIscrizioni ON GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
WHERE
  (
    (
      (GareLocalità.Livello) = "d"
    )
    AND (
      (MeetingIscrizioni.GaraAssente) = False
      AND MeetingIscrizioni.AssenzaOnLine = False
    )
  )
ORDER BY
  GareLocalità.Turno,
  GareLocalità.GaraNum,
  MeetingIscrizioni.Batteria,
  MeetingIscrizioni.PosizioneTempoIscrizione;
