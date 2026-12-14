UPDATE
  (
    GareLocalità
    INNER JOIN StampaProgramma ON GareLocalità.IdGaraLocalità = StampaProgramma.IdGaraLocalità
  )
  INNER JOIN (
    AssegnazioneCorsie
    INNER JOIN MeetingIscrizioni ON AssegnazioneCorsie.Ordine = MeetingIscrizioni.OrdinePartenza
  ) ON GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
SET
  MeetingIscrizioni.Corsia = AssegnazioneCorsie!Corsia
WHERE
  (
    (
      (GareLocalità.IdLocalità) = [Forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
    AND (
      (MeetingIscrizioni.GaraAssente) = False
    )
    AND (
      (AssegnazioneCorsie.NumCorsie) = [Forms]![LocalitàDati]![NCorsie]
    )
  );
