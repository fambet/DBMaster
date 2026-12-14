UPDATE
  GareLocalità
  INNER JOIN MeetingIscrizioni ON GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
SET
  MeetingIscrizioni.MinG = [min],
  MeetingIscrizioni.SecG = [sec],
  MeetingIscrizioni.CentG = [cent],
  MeetingIscrizioni.TempoGara = [min] * 60 + [sec] + [cent] / 100,
  MeetingIscrizioni.EsitoGara = 1
WHERE
  (
    (
      (GareLocalità.IdLocalità) = [forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
    AND (
      (MeetingIscrizioni.GaraAssente) = False
    )
    AND (
      (MeetingIscrizioni.Riserva) = False
    )
    AND (
      ([min] + [sec]) > 0
    )
  );
