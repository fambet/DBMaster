SELECT
  [ParametriSerie]![NumSerie] - Int(
    [OrdineTempoIscrizione] /(
      [ParametriSerie]![NumPartenti] * 2
    )
  ) AS Serie,
  Int(
    [OrdineTempoIscrizione] /(
      [ParametriSerie]![NumPartenti] * 2
    )
  ) AS Verifica
FROM
  GareLocalità
  INNER JOIN (
    ParametriSerie
    INNER JOIN MeetingIscrizioni ON ParametriSerie.IdgaraLocalità = MeetingIscrizioni.IdGaraLocalità
  ) ON GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
WHERE
  (
    (
      (MeetingIscrizioni.GaraAssente) = False
    )
    AND (
      (GareLocalità.DueAtletiCorsia) = True
    )
    AND (
      (GareLocalità.IdGaraLocalità) = 40
    )
  )
ORDER BY
  [ParametriSerie]![NumSerie] - Int(
    [OrdineTempoIscrizione] /(
      [ParametriSerie]![NumPartenti] * 2
    )
  );
