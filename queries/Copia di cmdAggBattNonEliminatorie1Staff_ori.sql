UPDATE
  ParametriSerie
  INNER JOIN qryMeetingIscrizioniAggBattStaff ON (
    ParametriSerie.IdgaraLocalità = qryMeetingIscrizioniAggBattStaff.IdGaraLocalità
  )
  AND (
    ParametriSerie.GruppoEta = qryMeetingIscrizioniAggBattStaff.GruppoEtà
  )
SET
  qryMeetingIscrizioniAggBattStaff.Serie = IIf(
    [avanzicorretto] > 0,
    IIf(
      [OrdineTempoIscrizione] >= [LimiteInferiore],
      [NumSerie],
      IIf(
        [OrdineTempoIscrizione] >= [LimiteInferiore2],
        [NumSerie] - 1,
        - Int(
          - [OrdineTempoIscrizione] / [ParametriSerie]![NumPartenti]
        )
      )
    ),
    - Int(
      - [OrdineTempoIscrizione] / [ParametriSerie]![NumPartenti]
    )
  );
