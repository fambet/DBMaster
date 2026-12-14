UPDATE
  GareLocalità
  INNER JOIN (
    ParametriSerie
    INNER JOIN MeetingIscrizioni ON ParametriSerie.IdgaraLocalità = MeetingIscrizioni.IdGaraLocalità
  ) ON GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
SET
  MeetingIscrizioni.Serie = [ParametriSerie]![NumSerie] -(
    - Int(
      - [OrdineTempoIscrizione] /(
        [ParametriSerie]![NumPartenti] * 2
      )
    )
  ) + 1
WHERE
  (
    (
      (MeetingIscrizioni.GaraAssente) = False
      AND MeetingIscrizioni.AssenzaOnLine = False
    )
    AND (
      (GareLocalità.DueAtletiCorsia) = True
    )
  );
