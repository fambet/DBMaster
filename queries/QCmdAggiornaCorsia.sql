UPDATE
  (
    AssegnazioneCorsie
    INNER JOIN MeetingIscrizioni ON AssegnazioneCorsie.Ordine = MeetingIscrizioni.OrdinePartenza
  )
  INNER JOIN (
    GareLocalità
    INNER JOIN StampaProgramma ON GareLocalità.IdGaraLocalità = StampaProgramma.IdGaraLocalità
  ) ON (
    GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
  )
  AND (
    AssegnazioneCorsie.NumCorsie = GareLocalità.Corsie
  )
SET
  MeetingIscrizioni.Corsia = AssegnazioneCorsie!Corsia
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
      (GareLocalità.DueAtletiCorsia) = False
    )
  );
