UPDATE
  Distanze
  INNER JOIN (
    GareLocalità
    INNER JOIN (
      MeetingIscrizioni
      INNER JOIN ParametriSerie ON MeetingIscrizioni.IdGaraLocalità = ParametriSerie.IdgaraLocalità
    ) ON GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
  ) ON Distanze.IdGara = GareLocalità.IdGara
SET
  MeetingIscrizioni.PosizioneTempoIscrizione = IIf(
    [Distanze]![Decrescente] = -1, [ParametriSerie]![NumIscritti] - [MeetingIscrizioni]![OrdineTempoIscrizione] + 1,
    [MeetingIscrizioni]![OrdineTempoIscrizione]
  )
WHERE
  (
    (
      (
        MeetingIscrizioni.OrdineTempoIscrizione
      ) > 0
      AND MeetingIscrizioni.GaraAssente = False
      AND MeetingIscrizioni.AssenzaOnLine = False
    )
  );
