UPDATE
  (
    MeetingIscrizioni
    INNER JOIN AssegnazioneCorsieDueAtleti ON (
      MeetingIscrizioni.OrdinePartenza = AssegnazioneCorsieDueAtleti.Ordine
    )
    AND (
      AssegnazioneCorsieDueAtleti.NumCorsie = GareLocalità.Corsie
    )
  )
  INNER JOIN (
    (
      GareLocalità
      INNER JOIN StampaProgramma ON GareLocalità.IdGaraLocalità = StampaProgramma.IdGaraLocalità
    )
    INNER JOIN PartentiPerBatteria ON (
      GareLocalità.IdGaraLocalità = PartentiPerBatteria.IdGaraLocalità
    )
    AND (
      AssegnazioneCorsieDueAtleti.NumPartenti = PartentiPerBatteria.PartentiBatteria
    )
  ) ON (
    MeetingIscrizioni.Batteria = PartentiPerBatteria.Batteria
  )
  AND (
    GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
  )
SET
  MeetingIscrizioni.Corsia = [AssegnazioneCorsieDueAtleti]![Corsia]
WHERE
  (
    (
      (GareLocalità.IdLocalità) = [Forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
    AND (
      (MeetingIscrizioni.GaraAssente) = False
      AND MeetingIscrizioni.AssenzaOnLine = False
    )
    AND (
      (GareLocalità.DueAtletiCorsia) = True
    )
  );
