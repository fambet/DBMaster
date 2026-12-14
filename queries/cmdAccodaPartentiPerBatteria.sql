INSERT INTO PartentiPerBatteria (
  IdGaraLocalità, Batteria, PartentiBatteria
)
SELECT
  MeetingIscrizioni.IdGaraLocalità,
  MeetingIscrizioni.Batteria,
  Count(MeetingIscrizioni.CodiceAtleta) AS PartentiBatteria
FROM
  GareLocalità
  INNER JOIN MeetingIscrizioni ON GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
WHERE
  (
    (
      (GareLocalità.IdLocalità) = [forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
    AND (
      (GareLocalità.DueAtletiCorsia) = True
    )
  )
GROUP BY
  MeetingIscrizioni.IdGaraLocalità,
  MeetingIscrizioni.Batteria;
