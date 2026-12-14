UPDATE
  GareLocalità
  INNER JOIN (
    ParametriSerie
    INNER JOIN MeetingIscrizioni ON ParametriSerie.IdgaraLocalità = MeetingIscrizioni.IdGaraLocalità
  ) ON GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
SET
  MeetingIscrizioni.Serie = IIf(
    [avanzicorretto] > 0,
    IIf(
      [PosizioneTempoIscrizione] > [LimiteInferiore],
      [NumSerie],
      - Int(
        - [PosizioneTempoIscrizione] / [ParametriSerie]![NumPartenti]
      )
    ),
    - Int(
      - [PosizioneTempoIscrizione] / [ParametriSerie]![NumPartenti]
    )
  )
WHERE
  (
    (
      (MeetingIscrizioni.GaraAssente) = False
      AND MeetingIscrizioni.AssenzaOnLine = False
    )
    AND (
      (GareLocalità.DueAtletiCorsia) = False
    )
  );
